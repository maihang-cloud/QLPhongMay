from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, send_file, Response
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from database import get_db_connection, init_db, encrypt_router_secret, decrypt_router_secret, get_or_create_env_secret
from report_exporter import (
    ROOMS_LIST,
    parse_report_date as parse_study_period_date,
    clean_and_group_departments,
    get_schedule_ca_slots,
    build_semester_report_excel,
    summarize_available_semesters,
    filter_schedules_for_report
)
from timezone_utils import (
    get_vn_today,
    get_vn_now_str,
    get_vn_now_iso,
    get_vn_today_iso,
    format_vn_datetime
)
from monthly_report_generator import (
    build_monthly_excel_report,
    build_monthly_word_report
)
from usage_report_generator import (
    get_ca_time_config,
    record_room_ca_session_sample,
    get_live_room_session_summary
)
from grandstream_router_monitor import (
    poll_all_routers_concurrently,
    reboot_grandstream_router,
    format_rate_human,
    format_bytes_human,
    DEFAULT_ROOM_MODELS,
    DEFAULT_LAN_SUBNETS
)
from functools import wraps
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.header import Header
from email.utils import formataddr
import html as html_lib
import pandas as pd
import urllib.request
import urllib.parse
import threading
import datetime
import smtplib
import secrets
import time
import json
import os
import io
import re

app = Flask(__name__)

# Hỗ trợ nhận diện đúng giao thức HTTPS phía sau Reverse Proxy của PythonAnywhere
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)

# ==========================================
# CẤU HÌNH BẢO MẬT & GOOGLE OAUTH 2.0
# ==========================================
# Điền trực tiếp GOOGLE_CLIENT_ID và GOOGLE_CLIENT_SECRET tại đây hoặc cấu hình trong file WSGI trên PythonAnywhere
GOOGLE_CLIENT_ID = os.environ.get('GOOGLE_CLIENT_ID', '').strip()
GOOGLE_CLIENT_SECRET = os.environ.get('GOOGLE_CLIENT_SECRET', '').strip()

# Tự động đọc từ file "gg client id code.txt" hoặc "gg clent id code.txt" khi chạy thử ở máy cá nhân
_possible_secret_files = [
    os.path.join(os.path.dirname(os.path.abspath(__file__)), 'gg client id code.txt'),
    os.path.join(os.path.dirname(os.path.abspath(__file__)), 'gg clent id code.txt'),
]
for _sec_file in _possible_secret_files:
    if (not GOOGLE_CLIENT_ID or not GOOGLE_CLIENT_SECRET) and os.path.exists(_sec_file):
        try:
            with open(_sec_file, 'r', encoding='utf-8') as _f:
                for _line in _f:
                    if _line.lower().startswith('client id:'):
                        GOOGLE_CLIENT_ID = _line.split(':', 1)[1].strip()
                    elif _line.lower().startswith('client secret:'):
                        GOOGLE_CLIENT_SECRET = _line.split(':', 1)[1].strip()
        except Exception:
            pass
    if GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET:
        break

# Khai báo Super Admin mặc định (Toàn quyền quản trị)
SUPER_ADMIN_EMAIL = "mlhang@hcmus.edu.vn"
ADMIN_EMAILS = [
    SUPER_ADMIN_EMAIL
]

# Tùy chọn: Giới hạn tên miền email được phép đăng nhập (Để danh sách rỗng [] nếu cho phép mọi tài khoản Google)
ALLOWED_EMAIL_DOMAINS = ["hcmus.edu.vn", "gmail.com"]


def get_current_user_email():
    """Lấy email người dùng đã xác thực từ Flask Session."""
    return session.get("user_email", "")


def get_current_user_name():
    """Lấy tên hiển thị của người dùng đã xác thực từ Flask Session."""
    email = get_current_user_email()
    name = session.get("user_name", "")
    if not name and email:
        return email.split("@")[0]
    return name


def get_admin_permissions_list(conn=None):
    """Lấy danh sách toàn bộ tài khoản phân quyền trong bảng admin_permissions."""
    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    try:
        rows = conn.execute(
            "SELECT * FROM admin_permissions ORDER BY CASE role WHEN 'super_admin' THEN 0 ELSE 1 END, id ASC"
        ).fetchall()
    except Exception:
        rows = []
    if close_after:
        conn.close()
    return rows


def get_user_admin_role(email=None, conn=None):
    """Xác định vai trò quản trị của email:
    - 'super_admin': Toàn quyền (mlhang@hcmus.edu.vn)
    - 'contributor': Quyền chỉ xem (Read-only) do Super Admin cấp trong bảng admin_permissions
    - None: Người dùng bình thường (không có quyền vào trang Quản trị)
    """
    target_email = (email if email is not None else get_current_user_email() or '').strip().lower()
    if not target_email:
        return None
    if target_email == SUPER_ADMIN_EMAIL.lower():
        return 'super_admin'

    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    try:
        row = conn.execute(
            "SELECT role FROM admin_permissions WHERE LOWER(email) = LOWER(?)",
            (target_email,)
        ).fetchone()
    except Exception:
        row = None
    if close_after:
        conn.close()

    if row and row['role'] in ('super_admin', 'contributor'):
        return row['role']
    return None


def get_all_admin_emails(conn=None):
    """Trả về danh sách các email có quyền truy cập Admin Panel (gồm Super Admin + Contributors)."""
    rows = get_admin_permissions_list(conn=conn)
    emails = [SUPER_ADMIN_EMAIL.lower()]
    for r in rows:
        em = (r['email'] or '').strip().lower()
        if em and em not in emails:
            emails.append(em)
    return emails


DEFAULT_TEACHER_PASSCODE = "QttB@2026"
RATE_LIMIT_MAX_REQUESTS = 2
RATE_LIMIT_WINDOW_SECONDS = 60


def is_user_blocked(email=None, conn=None):
    """Kiểm tra tài khoản email có nằm trong danh sách bị khóa vĩnh viễn (Block User) hay không."""
    target_email = (email if email is not None else get_current_user_email() or '').strip().lower()
    if not target_email:
        return False
    if target_email in get_all_admin_emails(conn=conn):
        return False

    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    row = conn.execute("SELECT id FROM blocked_users WHERE LOWER(email) = LOWER(?)", (target_email,)).fetchone()
    if close_after:
        conn.close()
    return bool(row)


def check_submission_rate_limit(email=None, conn=None):
    """Giới hạn tốc độ gửi (Rate Limiting): Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút (60 giây).
    Trả về (allowed: bool, retry_after_seconds: int).
    """
    target_email = (email if email is not None else get_current_user_email() or '').strip().lower()
    if not target_email:
        return False, RATE_LIMIT_WINDOW_SECONDS

    now_ts = time.time()
    cutoff_ts = now_ts - RATE_LIMIT_WINDOW_SECONDS

    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True

    # Dọn dẹp các log cũ quá 60 giây
    conn.execute("DELETE FROM submission_rate_logs WHERE created_ts < ?", (cutoff_ts,))
    conn.commit()

    rows = conn.execute(
        "SELECT created_ts FROM submission_rate_logs WHERE LOWER(email) = LOWER(?) AND created_ts >= ? ORDER BY created_ts ASC",
        (target_email, cutoff_ts)
    ).fetchall()

    if close_after:
        conn.close()

    if len(rows) >= RATE_LIMIT_MAX_REQUESTS:
        oldest_ts = float(rows[0]['created_ts'])
        retry_after = max(1, int(round((oldest_ts + RATE_LIMIT_WINDOW_SECONDS) - now_ts)))
        return False, retry_after

    return True, 0


def record_submission_rate_log(email=None, action_type='submit', conn=None):
    """Ghi nhận 1 lượt gửi đơn vào bảng kiểm soát tần suất (Rate Limiting)."""
    target_email = (email if email is not None else get_current_user_email() or '').strip().lower()
    if not target_email:
        return
    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    conn.execute(
        "INSERT INTO submission_rate_logs (email, action_type, created_ts) VALUES (?, ?, ?)",
        (target_email, action_type, time.time())
    )
    if close_after:
        conn.commit()
        conn.close()


def get_teacher_passcode(conn=None):
    """Lấy mã passcode nội bộ dành cho Thầy/Cô dùng Gmail cá nhân."""
    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    row = conn.execute("SELECT value FROM system_settings WHERE key = 'teacher_passcode'").fetchone()
    if close_after:
        conn.close()
    return row['value'] if (row and row['value']) else DEFAULT_TEACHER_PASSCODE


def get_booking_status_config(conn=None):
    """Lấy cấu hình trạng thái Khóa / Mở cổng Đăng ký mượn phòng từ bảng system_settings."""
    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    try:
        rows = conn.execute(
            "SELECT key, value FROM system_settings WHERE key IN ('booking_enabled', 'booking_disabled_notice')"
        ).fetchall()
    except Exception:
        rows = []
    if close_after:
        conn.close()

    cfg = {
        'enabled': True,
        'notice': 'Hệ thống đang tạm khóa đăng ký mượn phòng để Quản trị viên sắp xếp Thời khóa biểu. Quý Thầy/Cô vui lòng quay lại sau!'
    }
    for r in rows:
        k = str(r['key']).strip()
        v = str(r['value']).strip() if r['value'] is not None else ''
        if k == 'booking_enabled':
            cfg['enabled'] = (v != '0')
        elif k == 'booking_disabled_notice':
            if v:
                cfg['notice'] = v
    return cfg


def is_current_user_verified(conn=None):
    """Kiểm tra tài khoản hiện tại đã được xác thực tư cách Giảng viên hay chưa.
    - Tài khoản @hcmus.edu.vn hoặc có quyền Quản trị (Super Admin / Contributor): Tự động hợp lệ (Trusted).
    - Tài khoản @gmail.com hoặc domain khác: Phải có trong bảng verified_users (đã nhập Passcode).
    """
    email = get_current_user_email()
    if not email:
        return False
    if get_user_admin_role(email, conn=conn) in ('super_admin', 'contributor'):
        return True
    domain = email.split('@')[-1].lower()
    if domain == 'hcmus.edu.vn':
        return True

    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    row = conn.execute("SELECT id FROM verified_users WHERE LOWER(email) = LOWER(?)", (email,)).fetchone()
    if close_after:
        conn.close()

    is_ver = bool(row)
    session['is_verified'] = is_ver
    return is_ver


@app.before_request
def enforce_blocked_users():
    """Tự động kiểm tra và ngắt phiên truy cập ngay lập tức nếu tài khoản đang đăng nhập bị Admin khóa."""
    if request.endpoint in ('static', 'logout', 'login_page'):
        return None
    email = get_current_user_email()
    if email and is_user_blocked(email):
        session.clear()
        msg = f"Tài khoản ({email}) đã bị Quản trị viên khóa quyền truy cập hệ thống vĩnh viễn."
        if request.is_json or request.path.startswith('/submit_bulk_booking'):
            return jsonify({'success': False, 'blocked': True, 'message': msg}), 403
        flash(msg, "danger")
        return redirect(url_for('login_page'))
    return None


STANDARD_DEPARTMENTS = (
    'Khoa Vật lý',
    'Khoa Toán',
    'Khoa Công nghệ Thông tin',
    'Khoa Hóa',
    'Khoa Sinh',
    'Khoa Vật liệu',
    'Khoa Môi trường',
    'Khoa Địa chất',
    'Khoa Liên ngành',
    'Khoa Điện tử Viễn thông',
    'Khác',
)


def get_vn_weekday_label(date_str):
    """Chuyển đổi chuỗi ngày YYYY-MM-DD (hoặc DD/MM/YYYY) sang Thứ tiếng Việt."""
    d_obj = parse_study_period_date(date_str)
    if not d_obj:
        return ''
    wd = d_obj.weekday()  # 0=Mon .. 6=Sun
    return 'Chủ Nhật' if wd == 6 else f'Thứ {wd + 2}'


@app.context_processor
def inject_user_info():
    email = get_current_user_email()
    conn = get_db_connection()
    is_verified = is_current_user_verified(conn=conn) if email else False
    admin_role = get_user_admin_role(email, conn=conn) if email else None
    all_admins = get_all_admin_emails(conn=conn)
    booking_status_cfg = get_booking_status_config(conn=conn)
    conn.close()
    is_gmail = email.lower().endswith('@gmail.com') if email else False
    return dict(
        SUPER_ADMIN_EMAIL=SUPER_ADMIN_EMAIL,
        ADMIN_EMAILS=all_admins,
        current_user_email=email,
        current_user_name=get_current_user_name(),
        current_admin_role=admin_role,
        is_super_admin=(admin_role == 'super_admin'),
        is_contributor=(admin_role == 'contributor'),
        is_user_verified=is_verified,
        is_user_gmail=is_gmail,
        booking_status_cfg=booking_status_cfg,
        is_booking_closed=(not booking_status_cfg['enabled']),
        standard_departments=STANDARD_DEPARTMENTS
    )


@app.template_filter('vn_datetime')
def jinja_vn_datetime(dt_val, fmt='%H:%M %d/%m/%Y'):
    """Jinja filter định dạng hiển thị ngày giờ chuẩn Việt Nam."""
    return format_vn_datetime(dt_val, fmt=fmt)


@app.template_filter('vn_weekday')
def jinja_vn_weekday(date_val):
    """Jinja filter trả về Thứ (VD: Thứ 2 .. Chủ Nhật) từ chuỗi ngày."""
    return get_vn_weekday_label(date_val)


def login_required(f):
    """Yêu cầu đăng nhập Google trước khi thực hiện thao tác.
    Đồng thời kiểm tra tài khoản bị khóa và yêu cầu tài khoản (@gmail.com) xác minh Mã Passcode Giảng viên."""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        email = get_current_user_email()
        if not email:
            if request.is_json or request.path.startswith('/submit_bulk_booking'):
                return jsonify({'success': False, 'message': 'Vui lòng đăng nhập bằng tài khoản Google trước khi gửi yêu cầu.'}), 401
            flash("Vui lòng đăng nhập bằng tài khoản Google để tiếp tục.", "warning")
            return redirect(url_for('login_page', next=request.url))

        # Kiểm tra tài khoản có bị khóa vĩnh viễn hay không
        if is_user_blocked(email):
            session.clear()
            msg = f"Tài khoản ({email}) đã bị Quản trị viên khóa quyền truy cập hệ thống."
            if request.is_json or request.path.startswith('/submit_bulk_booking'):
                return jsonify({'success': False, 'blocked': True, 'message': msg}), 403
            flash(msg, "danger")
            return redirect(url_for('login_page'))

        # Kiểm tra xác thực Giảng viên đối với tài khoản Gmail cá nhân
        if not is_current_user_verified():
            if request.is_json or request.path.startswith('/submit_bulk_booking'):
                return jsonify({
                    'success': False,
                    'require_verification': True,
                    'message': 'Tài khoản cá nhân chưa xác minh Mã Passcode Giảng viên. Vui lòng xác minh để tiếp tục.'
                }), 403
            flash("Tài khoản Gmail của Quý Thầy/Cô cần xác minh Mã Passcode Giảng viên trước khi thực hiện thao tác.", "warning")
            return redirect(url_for('verify_passcode_page', next=request.url))

        return f(*args, **kwargs)
    return decorated_function


def admin_required(f):
    """Kiểm tra quyền truy cập Quản trị (Super Admin & Contributor):
    - Cho phép cả Super Admin và Contributor xem giao diện Admin Panel, tra cứu và tải file báo cáo (GET / ping).
    - Nếu là Contributor (chỉ có quyền Xem), chặn mọi thao tác chỉnh sửa / duyệt / xóa / thêm / cấu hình.
    """
    @wraps(f)
    def decorated_function(*args, **kwargs):
        user_email = get_current_user_email()
        if not user_email:
            flash("Vui lòng đăng nhập bằng tài khoản Google Quản trị viên.", "warning")
            return redirect(url_for('login_page', next=request.url))

        role = get_user_admin_role(user_email)
        if role not in ('super_admin', 'contributor'):
            flash(f"Bạn không có quyền truy cập trang Quản trị! (Tài khoản hiện tại: {user_email})", "danger")
            return redirect(url_for('home_page'))

        # Nếu là Contributor (Chỉ xem): chỉ cho phép xem trang, xem trạng thái mạng và xuất báo cáo Excel
        readonly_allowed_endpoints = {
            'admin_panel',
            'api_network_status',
            'admin_network_ping_now',
            'export_semester_report',
            'export_monthly_report_excel',
            'export_monthly_report_word',
            'export_overtime_excel',
            'export_worklog_excel'
        }
        if role == 'contributor' and (request.method == 'POST' and request.endpoint not in readonly_allowed_endpoints):
            msg = "Tài khoản Contributor chỉ có quyền XEM dữ liệu, không có quyền thực hiện thao tác thêm, sửa, duyệt hoặc xóa!"
            if request.is_json or request.path.startswith('/api/') or request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                return jsonify({'success': False, 'readonly': True, 'message': msg}), 403
            flash(f"🔒 {msg}", "warning")
            return redirect(request.referrer or url_for('admin_panel'))

        return f(*args, **kwargs)
    return decorated_function


# Thiết lập secret_key bảo mật từ biến môi trường / .env để mã hóa session
app.secret_key = get_or_create_env_secret('SECRET_KEY')
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'

app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # Giới hạn upload tối đa 10MB
app.config['TEMPLATES_AUTO_RELOAD'] = True
app.jinja_env.auto_reload = True

# Khởi tạo DB khi app bắt đầu chạy
with app.app_context():
    init_db()


# ==========================================
# HỆ THỐNG GỬI EMAIL THÔNG BÁO KẾT QUẢ TỰ ĐỘNG CHO USER (SMTP)
# ==========================================

def get_email_settings(conn=None):
    """Đọc cấu hình SMTP gửi email tự động từ bảng system_settings hoặc biến môi trường."""
    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True

    rows = conn.execute(
        "SELECT key, value FROM system_settings WHERE key IN ('smtp_enabled', 'smtp_email', 'smtp_password', 'smtp_sender_name', 'admin_notify_enabled')"
    ).fetchall()
    if close_after:
        conn.close()

    cfg = {r['key']: (r['value'] or '') for r in rows}
    smtp_enabled = cfg.get('smtp_enabled', '1') == '1'
    admin_notify_enabled = str(cfg.get('admin_notify_enabled', '1')).strip() != '0'
    smtp_email = (cfg.get('smtp_email') or os.environ.get('SMTP_EMAIL', 'mlhang@hcmus.edu.vn')).strip()
    smtp_password = (cfg.get('smtp_password') or os.environ.get('SMTP_PASSWORD', '')).strip()
    smtp_sender_name = (cfg.get('smtp_sender_name') or 'Hệ thống Phòng máy B4.2 - Phòng QTTB').strip()

    return {
        'enabled': smtp_enabled,
        'admin_notify_enabled': admin_notify_enabled,
        'email': smtp_email,
        'password': smtp_password,
        'sender_name': smtp_sender_name,
        'has_password': bool(smtp_password),
        'ready': bool(smtp_enabled and smtp_email and smtp_password)
    }


def send_smtp_email_sync(to_email, subject, html_body, text_body, email_cfg=None):
    """Thực hiện gửi email qua Gmail SMTP (TLS port 587). Trả về (success, message)."""
    if email_cfg is None:
        email_cfg = get_email_settings()

    to_email = (to_email or '').strip()
    if not to_email or '@' not in to_email:
        return False, "Yêu cầu không có địa chỉ email người nhận hợp lệ."

    if not email_cfg.get('enabled'):
        return False, "Tính năng gửi email tự động đang tắt."

    sender_email = email_cfg.get('email', '').strip()
    sender_pass = email_cfg.get('password', '').replace(' ', '').strip()
    sender_name = email_cfg.get('sender_name') or 'Hệ thống Phòng máy B4.2 - Phòng QTTB'

    if not sender_email or not sender_pass:
        return False, "Chưa cấu hình Mật khẩu ứng dụng (Google App Password) cho email gửi đi."

    msg = MIMEMultipart('alternative')
    msg['Subject'] = Header(subject, 'utf-8')
    msg['From'] = formataddr((str(Header(sender_name, 'utf-8')), sender_email))
    msg['To'] = to_email

    part_text = MIMEText(text_body, 'plain', 'utf-8')
    part_html = MIMEText(html_body, 'html', 'utf-8')
    msg.attach(part_text)
    msg.attach(part_html)

    try:
        with smtplib.SMTP('smtp.gmail.com', 587, timeout=15) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(sender_email, sender_pass)
            server.sendmail(sender_email, [to_email], msg.as_string())
        return True, f"Đã gửi email tới {to_email}"
    except Exception as e:
        return False, f"Lỗi SMTP: {e}"


def build_request_notification_email(req_type, record, new_status, admin_note='', dashboard_url=''):
    """Tạo tiêu đề, nội dung HTML và Plain-text trang trọng (không dùng icon) cho email trả kết quả yêu cầu của User."""
    rec = dict(record)
    room = str(rec.get('room') or '').replace('Phòng ', '').replace('P.', '').strip()
    user_email = (rec.get('email') or '').strip()
    note_clean = (admin_note or rec.get('admin_note') or '').strip()
    now_str = get_vn_now_str('%H:%M %d/%m/%Y')

    if req_type == 'booking':
        user_name = rec.get('requester_name') or user_email.split('@')[0]
        type_title = "YÊU CẦU ĐĂNG KÝ MƯỢN PHÒNG MÁY"
        day_str = f"Thứ {rec.get('day_of_week')}"
        period_str = f"Tiết {rec.get('start_period'):g} - {rec.get('end_period'):g}" if isinstance(rec.get('start_period'), (int, float)) else f"Tiết {rec.get('start_period')} - {rec.get('end_period')}"
        subj_info = rec.get('subject_name') or rec.get('purpose') or 'Mượn phòng máy'
        subject = f"Phản hồi yêu cầu đăng ký mượn phòng máy P.{room} ({day_str}, {period_str}) - Phòng máy tính B4.2"

        if new_status == 'Processing':
            status_badge = "ĐÃ TIẾP NHẬN"
            badge_bg, badge_color = "#E0F2FE", "#0369A1"
            lead_msg = f"Bộ phận Quản lý Phòng máy (Phòng QTTB) đã tiếp nhận yêu cầu mượn <strong>Phòng {room}</strong> của Quý Thầy/Cô và đang tiến hành kiểm tra lịch phòng / chuẩn bị phần mềm."
        elif new_status == 'Approved':
            status_badge = "ĐÃ DUYỆT MƯỢN PHÒNG"
            badge_bg, badge_color = "#DCFCE7", "#15803D"
            lead_msg = f"Yêu cầu đăng ký mượn <strong>Phòng {room}</strong> ({day_str}, {period_str}) của Quý Thầy/Cô đã được <strong>DUYỆT</strong> và cập nhật vào Thời khóa biểu vận hành phòng máy."
        else:
            status_badge = "TỪ CHỐI YÊU CẦU"
            badge_bg, badge_color = "#FEE2E2", "#B91C1C"
            lead_msg = f"Rất tiếc, yêu cầu đăng ký mượn <strong>Phòng {room}</strong> ({day_str}, {period_str}) của Quý Thầy/Cô đã bị <strong>TỪ CHỐI</strong> (thông tin gửi không hợp lệ hoặc trùng lịch). Quý Thầy/Cô vui lòng xem lý do phản hồi bên dưới."

        detail_rows = [
            ("Người đăng ký", f"{user_name} ({rec.get('department') or 'Đơn vị'})"),
            ("Phòng máy", f"Phòng {room} - Tòa B4.2"),
            ("Thời gian đăng ký", f"{day_str} | {period_str} (Tuần/Ngày: {rec.get('study_period') or 'Hiện tại'})"),
            ("Môn học / Lớp", f"{subj_info} {(' - Lớp ' + str(rec.get('class_code'))) if rec.get('class_code') else ''}"),
            ("Mục đích & Phần mềm", f"{rec.get('purpose') or 'Giảng dạy'}{(' - Phần mềm yêu cầu: ' + str(rec.get('software_required'))) if rec.get('software_required') else ''}")
        ]

    elif req_type == 'issue':
        user_name = rec.get('reporter_name') or user_email.split('@')[0]
        type_title = "BÁO CÁO SỰ CỐ KỸ THUẬT PHÒNG MÁY"
        machine_no = rec.get('machine_number') or 'N/A'
        subject = f"Phản hồi yêu cầu báo cáo sự cố kỹ thuật P.{room} (Máy {machine_no}) - Phòng máy tính B4.2"

        if new_status == 'Processing':
            status_badge = "ĐÃ TIẾP NHẬN"
            badge_bg, badge_color = "#E0F2FE", "#0369A1"
            lead_msg = f"Kỹ thuật viên Phòng máy B4.2 đã tiếp nhận thông tin báo sự cố tại <strong>Phòng {room} (Máy {machine_no})</strong> và đang tiến hành kiểm tra, xử lý."
        else:
            status_badge = "ĐÃ XONG / ĐÃ KHẮC PHỤC"
            badge_bg, badge_color = "#DCFCE7", "#15803D"
            lead_msg = f"Sự cố kỹ thuật tại <strong>Phòng {room} (Máy {machine_no})</strong> do Quý Thầy/Cô phản ánh đã được Kỹ thuật viên Phòng máy kiểm tra và khắc phục hoàn tất."

        detail_rows = [
            ("Người báo sự cố", f"{user_name} ({rec.get('department') or 'Đơn vị'})"),
            ("Vị trí thiết bị", f"Phòng {room} - Máy số: {machine_no}"),
            ("Phân loại sự cố", str(rec.get('issue_category') or 'Sự cố kỹ thuật')),
            ("Mô tả chi tiết", str(rec.get('description') or ''))
        ]

    else:  # cancellation
        user_name = rec.get('teacher_name') or user_email.split('@')[0]
        type_title = "THÔNG BÁO NGHỈ HỌC / BÁO VẮNG ĐỘT XUẤT"
        cancel_date = rec.get('cancel_date') or ''
        period_str = rec.get('period') or ''
        subject = f"Phản hồi yêu cầu thông báo nghỉ học P.{room} (Ngày {cancel_date}) - Phòng máy tính B4.2"

        if new_status == 'Processing':
            status_badge = "ĐÃ TIẾP NHẬN"
            badge_bg, badge_color = "#E0F2FE", "#0369A1"
            lead_msg = f"Bộ phận Quản lý Phòng máy B4.2 đã tiếp nhận thông báo nghỉ học tại <strong>Phòng {room}</strong> (Ngày {cancel_date}, {period_str})."
        else:
            status_badge = "ĐÃ DUYỆT THÔNG BÁO NGHỈ"
            badge_bg, badge_color = "#DCFCE7", "#15803D"
            lead_msg = f"Thông báo nghỉ học tại <strong>Phòng {room}</strong> (Ngày {cancel_date}, {period_str}) của Quý Thầy/Cô đã được duyệt và chuyển thông tin tới bộ phận Trực đóng/mở cửa phòng máy."

        cancel_wd = get_vn_weekday_label(cancel_date)
        cancel_date_disp = f"{cancel_date} ({cancel_wd})" if cancel_wd else str(cancel_date)
        detail_rows = [
            ("Giảng viên thông báo", str(user_name)),
            ("Khoa / Đơn vị", str(rec.get('department') or 'Chưa chọn')),
            ("Phòng máy", f"Phòng {room} - Tòa B4.2"),
            ("Ngày báo nghỉ", cancel_date_disp),
            ("Ca / Tiết nghỉ", str(period_str)),
            ("Lý do", str(rec.get('reason') or 'Báo nghỉ đột xuất'))
        ]

    rows_html = ""
    rows_text = []
    for k, v in detail_rows:
        v_html = html_lib.escape(str(v)).replace('\n', '<br>')
        rows_html += f"""
        <tr>
            <td style="padding: 10px 14px; border-bottom: 1px solid #E2E8F0; color: #475569; font-weight: 600; width: 36%; font-size: 14px; vertical-align: top;">{html_lib.escape(str(k))}</td>
            <td style="padding: 10px 14px; border-bottom: 1px solid #E2E8F0; color: #0F172A; font-weight: 500; font-size: 14px; line-height: 1.5;">{v_html}</td>
        </tr>
        """
        rows_text.append(f"- {k}: {v}")

    note_block_html = ""
    note_block_text = ""
    if note_clean:
        note_html = html_lib.escape(note_clean).replace('\n', '<br>')
        note_block_html = f"""
        <div style="margin-top: 18px; padding: 14px 16px; background-color: #F0FDFA; border-left: 4px solid #0D9488; border-radius: 6px;">
            <div style="font-size: 13px; font-weight: 700; color: #0F766E; text-transform: uppercase; margin-bottom: 4px;">
                Phản hồi / Ghi chú từ Quản trị viên Phòng máy (QTTB):
            </div>
            <div style="font-size: 14px; color: #134E4A; line-height: 1.5;">
                {note_html}
            </div>
        </div>
        """
        note_block_text = f"\n[Phản hồi từ QTTB]: {note_clean}\n"

    dashboard_btn_html = ""
    if dashboard_url:
        dashboard_btn_html = f"""
        <div style="text-align: center; margin-top: 22px;">
            <a href="{dashboard_url}" style="display: inline-block; background-color: #0F2942; color: #FFFFFF; text-decoration: none; font-weight: 700; font-size: 14px; padding: 10px 24px; border-radius: 6px;">
                Xem chi tiết trên Hệ thống Quản lý Phòng máy
            </a>
        </div>
        """

    signature_text = "Bộ phận quản lý phòng máy"

    html_body = f"""<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin: 0; padding: 20px; background-color: #F1F5F9; font-family: 'Segoe UI', Roboto, Arial, sans-serif; color: #1E293B;">
    <div style="max-width: 640px; margin: 0 auto; background-color: #FFFFFF; border-radius: 10px; overflow: hidden; box-shadow: 0 4px 15px rgba(15, 41, 66, 0.08); border: 1px solid #E2E8F0;">
        <div style="background: linear-gradient(135deg, #0F2942 0%, #1E3A5F 100%); padding: 20px 26px; color: #FFFFFF; text-align: center;">
            <h2 style="margin: 0; font-size: 18px; font-weight: 700; color: #FFFFFF; letter-spacing: 0.5px; text-align: center;">
                PHÒNG MÁY TÍNH B4.2
            </h2>
        </div>

        <div style="padding: 26px;">
            <div style="margin-bottom: 18px;">
                <span style="display: inline-block; background-color: {badge_bg}; color: {badge_color}; font-weight: 700; font-size: 12.5px; padding: 6px 14px; border-radius: 4px; letter-spacing: 0.3px;">
                    TRẠNG THÁI: {status_badge}
                </span>
                <div style="font-size: 12px; color: #64748B; margin-top: 6px;">Thời gian cập nhật: {now_str}</div>
            </div>

            <p style="font-size: 15px; line-height: 1.6; margin-top: 0;">
                Kính gửi Thầy/Cô <strong>{html_lib.escape(str(user_name))}</strong>,
            </p>
            <p style="font-size: 14.5px; line-height: 1.6; color: #334155;">
                {lead_msg}
            </p>

            {note_block_html}

            <div style="margin-top: 20px; border: 1px solid #E2E8F0; border-radius: 8px; overflow: hidden;">
                <div style="background-color: #F8FAFC; padding: 10px 14px; font-size: 12.5px; font-weight: 700; color: #0F2942; border-bottom: 1px solid #E2E8F0; text-transform: uppercase;">
                    THÔNG TIN CHI TIẾT — {type_title}
                </div>
                <table style="width: 100%; border-collapse: collapse;">
                    {rows_html}
                </table>
            </div>

            {dashboard_btn_html}

            <div style="margin-top: 26px; padding-top: 16px; border-top: 1px solid #E2E8F0; font-size: 14px; color: #1E293B; line-height: 1.6;">
                <div>Trân trọng,</div>
                <div style="font-weight: 700; color: #0F2942; margin-top: 4px;">
                    {signature_text}
                </div>
            </div>
        </div>

        <div style="background-color: #0F2942; color: #CBD5E1; padding: 16px 26px; font-size: 12px; line-height: 1.6;">
            <div style="color: #FFFFFF; font-weight: 700;">
                Hệ thống Phòng máy tính - Phòng Quản trị Thiết bị - Tòa B4.2 – Cơ sở 2
            </div>
            <div>Điện thoại hỗ trợ kỹ thuật: 0853212259 – Email: <a href="mailto:mlhang@hcmus.edu.vn" style="color: #2DD4BF; text-decoration: none;">mlhang@hcmus.edu.vn</a> | Trực đóng/mở cửa: 0931437955</div>
        </div>
    </div>
</body>
</html>"""

    text_body = (
        f"Kính gửi Thầy/Cô {user_name},\n\n"
        f"Trạng thái xử lý ({type_title}): {status_badge}\n"
        f"{re.sub(r'<[^>]+>', '', lead_msg)}\n"
        f"{note_block_text}\n"
        f"Thông tin chi tiết:\n" + "\n".join(rows_text) + "\n\n"
        f"Trân trọng,\n"
        f"{signature_text}\n"
    )

    return subject, html_body, text_body


def notify_user_on_status_change(req_type, record, new_status, admin_note='', conn=None):
    """Gửi email thông báo kết quả xử lý yêu cầu tới email đăng nhập của User (chạy ngầm qua Thread)."""
    if not record:
        return ""
    rec = dict(record)
    to_email = (rec.get('email') or '').strip()
    if not to_email or '@' not in to_email:
        return " (Yêu cầu này không có email người gửi)"

    email_cfg = get_email_settings(conn=conn)
    if not email_cfg.get('enabled'):
        return ""

    try:
        dashboard_url = url_for('my_dashboard', _external=True)
    except Exception:
        dashboard_url = ""

    subject, html_body, text_body = build_request_notification_email(
        req_type=req_type,
        record=rec,
        new_status=new_status,
        admin_note=admin_note,
        dashboard_url=dashboard_url
    )

    if not email_cfg.get('ready'):
        return f" (⚠️ Chưa cấu hình App Password gửi mail tự động cho {to_email} — bấm '📧 Cấu hình Email' hoặc nút ✉️ để gửi)"

    def _bg_worker():
        send_smtp_email_sync(to_email, subject, html_body, text_body, email_cfg=email_cfg)

    threading.Thread(target=_bg_worker, daemon=True).start()
    return f" (📧 Đã gửi email thông báo kết quả tới {to_email})"


def build_admin_alert_email(req_type, data, admin_panel_url=''):
    """Tạo tiêu đề, nội dung HTML và Plain-text trang trọng thông báo tức thời cho Admin khi User gửi yêu cầu mới."""
    now_str = get_vn_now_str('%H:%M %d/%m/%Y')

    if req_type == 'bulk_booking':
        items = list(data.get('items') or [])
        requester_name = str(data.get('requester_name') or 'Giảng viên')
        user_email = str(data.get('email') or '').strip()
        department = str(data.get('department') or 'Đơn vị')
        count = len(items)

        subject = f"[ĐƠN MƯỢN NHIỀU PHÒNG MỚI] {requester_name} ({department}) đăng ký {count} môn học"
        type_title = "ĐƠN ĐĂNG KÝ MƯỢN NHIỀU PHÒNG (GIỎ HÀNG)"
        lead_msg = f"Giảng viên <strong>{html_lib.escape(requester_name)}</strong> ({html_lib.escape(department)} - <a href='mailto:{html_lib.escape(user_email)}'>{html_lib.escape(user_email)}</a>) vừa gửi đơn đăng ký giỏ hàng gồm <strong>{count} môn học</strong> vào hệ thống."

        table_rows_html = ""
        table_rows_text = []
        for idx, it in enumerate(items, 1):
            r_room = str(it.get('room') or 'Tùy ý').replace('Phòng ', '')
            r_dow = f"Thứ {it.get('day_of_week')}"
            r_period = f"Tiết {it.get('start_period'):g} - {it.get('end_period'):g}" if isinstance(it.get('start_period'), (int, float)) else f"Tiết {it.get('start_period')} - {it.get('end_period')}"
            r_subj = str(it.get('subject_name') or 'Thực hành')
            r_class = str(it.get('class_code') or '')
            r_date = str(it.get('study_period') or it.get('study_date') or 'Theo TKB')
            r_sw = str(it.get('software_required') or '')
            r_class_html = f" <span style=\"color:#64748B; font-weight:normal;\">({html_lib.escape(r_class)})</span>" if r_class else ""

            table_rows_html += f"""
            <tr>
                <td style="padding: 8px 10px; border-bottom: 1px solid #E2E8F0; font-size: 13px; text-align: center; color: #64748B;">{idx}</td>
                <td style="padding: 8px 10px; border-bottom: 1px solid #E2E8F0; font-size: 13px; font-weight: 700; color: #0F2942;">Phòng {html_lib.escape(r_room)}</td>
                <td style="padding: 8px 10px; border-bottom: 1px solid #E2E8F0; font-size: 13px; color: #334155;">{html_lib.escape(r_dow)} | {html_lib.escape(r_period)}<br><small style="color: #64748B;">({html_lib.escape(r_date)})</small></td>
                <td style="padding: 8px 10px; border-bottom: 1px solid #E2E8F0; font-size: 13px; color: #0F172A; font-weight: 600;">{html_lib.escape(r_subj)}{r_class_html}</td>
                <td style="padding: 8px 10px; border-bottom: 1px solid #E2E8F0; font-size: 12.5px; color: #475569;">{html_lib.escape(r_sw) if r_sw else 'Mặc định'}</td>
            </tr>
            """
            table_rows_text.append(f"{idx}. P.{r_room} | {r_dow} ({r_period}, {r_date}) | {r_subj} | Phần mềm: {r_sw or 'Mặc định'}")

        content_block_html = f"""
        <div style="margin-top: 18px; border: 1px solid #E2E8F0; border-radius: 8px; overflow: hidden;">
            <div style="background-color: #F8FAFC; padding: 10px 14px; font-size: 12.5px; font-weight: 700; color: #0F2942; border-bottom: 1px solid #E2E8F0; text-transform: uppercase;">
                DANH SÁCH {count} MÔN HỌC ĐĂNG KÝ
            </div>
            <table style="width: 100%; border-collapse: collapse;">
                <thead>
                    <tr style="background-color: #F1F5F9; color: #475569; font-size: 12px; text-transform: uppercase;">
                        <th style="padding: 6px 10px; border-bottom: 1px solid #E2E8F0; text-align: center; width: 40px;">#</th>
                        <th style="padding: 6px 10px; border-bottom: 1px solid #E2E8F0; text-align: left;">Phòng</th>
                        <th style="padding: 6px 10px; border-bottom: 1px solid #E2E8F0; text-align: left;">Thời gian</th>
                        <th style="padding: 6px 10px; border-bottom: 1px solid #E2E8F0; text-align: left;">Môn / Lớp</th>
                        <th style="padding: 6px 10px; border-bottom: 1px solid #E2E8F0; text-align: left;">Phần mềm</th>
                    </tr>
                </thead>
                <tbody>
                    {table_rows_html}
                </tbody>
            </table>
        </div>
        """
        detail_text = "\n".join(table_rows_text)

    else:
        rec = dict(data)
        room = str(rec.get('room') or '').replace('Phòng ', '').replace('P.', '').strip()
        user_email = (rec.get('email') or '').strip()

        if req_type == 'booking':
            user_name = rec.get('requester_name') or user_email.split('@')[0]
            type_title = "YÊU CẦU ĐĂNG KÝ MƯỢN PHÒNG MÁY"
            day_str = f"Thứ {rec.get('day_of_week')}"
            period_str = f"Tiết {rec.get('start_period'):g} - {rec.get('end_period'):g}" if isinstance(rec.get('start_period'), (int, float)) else f"Tiết {rec.get('start_period')} - {rec.get('end_period')}"
            subj_info = rec.get('subject_name') or rec.get('purpose') or 'Mượn phòng máy'
            subject = f"[YÊU CẦU MƯỢN PHÒNG MỚI] P.{room} - GV {user_name} ({day_str}, {period_str})"
            lead_msg = f"Giảng viên <strong>{html_lib.escape(str(user_name))}</strong> vừa gửi yêu cầu đăng ký mượn <strong>Phòng {room}</strong> qua hệ thống trực tuyến."

            class_suffix = f" - Lớp {rec.get('class_code')}" if rec.get('class_code') else ""
            software_suffix = f" - Phần mềm yêu cầu: {rec.get('software_required')}" if rec.get('software_required') else ""

            detail_rows = [
                ("Giảng viên đăng ký", f"{user_name} ({rec.get('department') or 'Đơn vị'})"),
                ("Email liên hệ", user_email or 'Chưa cung cấp'),
                ("Phòng máy yêu cầu", f"Phòng {room} - Tòa B4.2"),
                ("Thời gian đăng ký", f"{day_str} | {period_str} (Tuần/Ngày: {rec.get('study_period') or 'Hiện tại'})"),
                ("Môn học / Lớp", f"{subj_info}{class_suffix}"),
                ("Mục đích & Phần mềm", f"{rec.get('purpose') or 'Giảng dạy'}{software_suffix}")
            ]

        elif req_type == 'cancellation':
            user_name = rec.get('teacher_name') or user_email.split('@')[0]
            type_title = "THÔNG BÁO BÁO VẮNG / NGHỈ HỌC ĐỘT XUẤT"
            cancel_date = rec.get('cancel_date') or ''
            period_str = rec.get('period') or ''
            subject = f"[BÁO VẮNG GẤP] P.{room} - GV {user_name} (Ngày {cancel_date}, {period_str})"
            lead_msg = f"Giảng viên <strong>{html_lib.escape(str(user_name))}</strong> vừa gửi thông báo nghỉ học đột xuất tại <strong>Phòng {room}</strong>."

            cancel_wd = get_vn_weekday_label(cancel_date)
            cancel_date_disp = f"{cancel_date} ({cancel_wd})" if cancel_wd else str(cancel_date)
            detail_rows = [
                ("Giảng viên báo nghỉ", str(user_name)),
                ("Khoa / Đơn vị", str(rec.get('department') or 'Chưa chọn')),
                ("Email liên hệ", user_email or 'Chưa cung cấp'),
                ("Phòng máy", f"Phòng {room} - Tòa B4.2"),
                ("Ngày báo nghỉ", cancel_date_disp),
                ("Ca / Tiết nghỉ", str(period_str)),
                ("Lý do báo vắng", str(rec.get('reason') or 'Báo nghỉ đột xuất'))
            ]

        else:  # issue
            user_name = rec.get('reporter_name') or user_email.split('@')[0]
            type_title = "BÁO CÁO SỰ CỐ KỸ THUẬT PHÒNG MÁY"
            machine_no = rec.get('machine_number') or 'N/A'
            category = str(rec.get('issue_category') or 'Sự cố kỹ thuật')
            subject = f"[BÁO CÁO SỰ CỐ MỚI] P.{room} (Máy {machine_no}) - {category}"
            lead_msg = f"Người dùng <strong>{html_lib.escape(str(user_name))}</strong> vừa gửi báo cáo sự cố kỹ thuật tại <strong>Phòng {room} (Máy số {machine_no})</strong>."

            detail_rows = [
                ("Người báo sự cố", f"{user_name} ({rec.get('department') or 'Đơn vị'})"),
                ("Email liên hệ", user_email or 'Chưa cung cấp'),
                ("Vị trí thiết bị", f"Phòng {room} - Máy số: {machine_no}"),
                ("Phân loại sự cố", category),
                ("Mô tả chi tiết", str(rec.get('description') or ''))
            ]

        rows_html = ""
        rows_text = []
        for k, v in detail_rows:
            v_html = html_lib.escape(str(v)).replace('\n', '<br>')
            rows_html += f"""
            <tr>
                <td style="padding: 10px 14px; border-bottom: 1px solid #E2E8F0; color: #475569; font-weight: 600; width: 36%; font-size: 14px; vertical-align: top;">{html_lib.escape(str(k))}</td>
                <td style="padding: 10px 14px; border-bottom: 1px solid #E2E8F0; color: #0F172A; font-weight: 500; font-size: 14px; line-height: 1.5;">{v_html}</td>
            </tr>
            """
            rows_text.append(f"- {k}: {v}")

        content_block_html = f"""
        <div style="margin-top: 18px; border: 1px solid #E2E8F0; border-radius: 8px; overflow: hidden;">
            <div style="background-color: #F8FAFC; padding: 10px 14px; font-size: 12.5px; font-weight: 700; color: #0F2942; border-bottom: 1px solid #E2E8F0; text-transform: uppercase;">
                THÔNG TIN CHI TIẾT YÊU CẦU MỚI
            </div>
            <table style="width: 100%; border-collapse: collapse;">
                {rows_html}
            </table>
        </div>
        """
        detail_text = "\n".join(rows_text)

    action_btn_html = ""
    if admin_panel_url:
        action_btn_html = f"""
        <div style="text-align: center; margin-top: 24px;">
            <a href="{admin_panel_url}" style="display: inline-block; background-color: #0F2942; color: #FFFFFF; text-decoration: none; font-weight: 700; font-size: 14px; padding: 12px 28px; border-radius: 6px; box-shadow: 0 2px 6px rgba(15, 41, 66, 0.2);">
                Mở Trang Quản Trị Xử Lý Ngay &rarr;
            </a>
        </div>
        """

    html_body = f"""<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin: 0; padding: 20px; background-color: #F1F5F9; font-family: 'Segoe UI', Roboto, Arial, sans-serif; color: #1E293B;">
    <div style="max-width: 640px; margin: 0 auto; background-color: #FFFFFF; border-radius: 10px; overflow: hidden; box-shadow: 0 4px 15px rgba(15, 41, 66, 0.08); border: 1px solid #E2E8F0;">
        <div style="background: linear-gradient(135deg, #0F2942 0%, #0D9488 100%); padding: 20px 26px; color: #FFFFFF; text-align: center;">
            <div style="font-size: 11px; text-transform: uppercase; letter-spacing: 1.5px; color: #99F6E4; font-weight: 700; margin-bottom: 4px;">
                THÔNG BÁO QUẢN TRỊ VIÊN
            </div>
            <h2 style="margin: 0; font-size: 18px; font-weight: 700; color: #FFFFFF; letter-spacing: 0.5px;">
                HỆ THỐNG PHÒNG MÁY TÍNH B4.2
            </h2>
        </div>

        <div style="padding: 26px;">
            <div style="margin-bottom: 16px;">
                <span style="display: inline-block; background-color: #EFF6FF; color: #1D4ED8; font-weight: 700; font-size: 12.5px; padding: 6px 14px; border-radius: 4px; border: 1px solid #BFDBFE;">
                    YÊU CẦU MỚI: {type_title}
                </span>
                <div style="font-size: 12px; color: #64748B; margin-top: 6px;">Thời gian gửi: {now_str}</div>
            </div>

            <p style="font-size: 15px; line-height: 1.6; margin-top: 0; color: #0F172A;">
                Kính gửi <strong>Quản trị viên (Chị Hằng)</strong>,
            </p>
            <p style="font-size: 14.5px; line-height: 1.6; color: #334155;">
                {lead_msg}
            </p>

            {content_block_html}

            {action_btn_html}

            <div style="margin-top: 26px; padding-top: 16px; border-top: 1px solid #E2E8F0; font-size: 13px; color: #64748B; line-height: 1.5;">
                * Email này được gửi tự động tới hộp thư Quản trị viên (<code>mlhang@hcmus.edu.vn</code>) để hỗ trợ phản hồi và duyệt đơn cho Giảng viên nhanh nhất.
            </div>
        </div>

        <div style="background-color: #0F2942; color: #CBD5E1; padding: 14px 26px; font-size: 12px; line-height: 1.5;">
            <div style="color: #FFFFFF; font-weight: 700;">
                Phòng Quản trị Thiết bị - Tòa B4.2 – Cơ sở 2 Linh Trung
            </div>
            <div style="color: #94A3B8;">Hệ thống Quản lý Thời khóa biểu &amp; Vận hành Phòng máy tính</div>
        </div>
    </div>
</body>
</html>"""

    text_body = (
        f"[THÔNG BÁO QUẢN TRỊ VIÊN] YÊU CẦU MỚI TỪ USER ({type_title})\n\n"
        f"Thời gian: {now_str}\n"
        f"{re.sub(r'<[^>]+>', '', lead_msg)}\n\n"
        f"Thông tin chi tiết:\n{detail_text}\n\n"
        f"Vào Admin Panel xử lý: {admin_panel_url}\n"
    )

    return subject, html_body, text_body


def notify_admin_on_new_request(req_type, data, conn=None):
    """Gửi email thông báo nghiệp vụ tức thời cho Admin khi có yêu cầu mới từ User (chạy ngầm qua Thread)."""
    try:
        email_cfg = get_email_settings(conn=conn)
        if not email_cfg.get('enabled') or not email_cfg.get('ready') or not email_cfg.get('admin_notify_enabled', True):
            return

        admin_email = (email_cfg.get('email') or SUPER_ADMIN_EMAIL or 'mlhang@hcmus.edu.vn').strip()
        if not admin_email or '@' not in admin_email:
            return

        try:
            if req_type in ('booking', 'bulk_booking'):
                admin_url = url_for('admin_panel', tab='requests', _external=True)
            elif req_type == 'cancellation':
                admin_url = url_for('admin_panel', tab='cancellations', _external=True)
            elif req_type == 'issue':
                admin_url = url_for('admin_panel', tab='issues', _external=True)
            else:
                admin_url = url_for('admin_panel', _external=True)
        except Exception:
            admin_url = ""

        subject, html_body, text_body = build_admin_alert_email(req_type, data, admin_panel_url=admin_url)

        def _bg_worker():
            send_smtp_email_sync(admin_email, subject, html_body, text_body, email_cfg=email_cfg)

        threading.Thread(target=_bg_worker, daemon=True).start()
    except Exception as e:
        print(f"[Admin Notify Error] {e}")


# ==========================================
# PHÂN HỆ XÁC THỰC GOOGLE OAUTH 2.0
# ==========================================

@app.route('/login')
def login_page():
    next_url = request.args.get('next') or url_for('home_page')
    if get_current_user_email():
        return redirect(next_url)
    oauth_configured = bool(GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET)
    return render_template('login.html', next_url=next_url, oauth_configured=oauth_configured)


@app.route('/login/google')
def google_login():
    next_url = request.args.get('next') or url_for('home_page')
    session['next_url'] = next_url

    if not GOOGLE_CLIENT_ID or not GOOGLE_CLIENT_SECRET:
        flash("Hệ thống chưa được cấu hình GOOGLE_CLIENT_ID và GOOGLE_CLIENT_SECRET.", "danger")
        return redirect(url_for('login_page', next=next_url))

    state = secrets.token_urlsafe(24)
    session['oauth_state'] = state
    redirect_uri = url_for('google_callback', _external=True)

    params = {
        'client_id': GOOGLE_CLIENT_ID,
        'redirect_uri': redirect_uri,
        'response_type': 'code',
        'scope': 'openid email profile',
        'state': state,
        'prompt': 'select_account'
    }
    auth_url = 'https://accounts.google.com/o/oauth2/v2/auth?' + urllib.parse.urlencode(params)
    return redirect(auth_url)


@app.route('/auth/google/callback')
def google_callback():
    error = request.args.get('error')
    if error:
        flash(f"Đăng nhập Google bị hủy hoặc gặp lỗi: {error}", "danger")
        return redirect(url_for('login_page'))

    state = request.args.get('state')
    if not state or state != session.pop('oauth_state', None):
        flash("Phiên xác thực không hợp lệ (CSRF State Mismatch). Vui lòng thử lại.", "danger")
        return redirect(url_for('login_page'))

    code = request.args.get('code')
    if not code:
        flash("Không nhận được mã xác thực từ Google.", "danger")
        return redirect(url_for('login_page'))

    redirect_uri = url_for('google_callback', _external=True)
    token_data = urllib.parse.urlencode({
        'code': code,
        'client_id': GOOGLE_CLIENT_ID,
        'client_secret': GOOGLE_CLIENT_SECRET,
        'redirect_uri': redirect_uri,
        'grant_type': 'authorization_code'
    }).encode('utf-8')

    try:
        token_req = urllib.request.Request(
            'https://oauth2.googleapis.com/token',
            data=token_data,
            headers={'Content-Type': 'application/x-www-form-urlencoded'}
        )
        with urllib.request.urlopen(token_req, timeout=10) as resp:
            token_json = json.loads(resp.read().decode('utf-8'))

        access_token = token_json.get('access_token')
        if not access_token:
            flash("Không lấy được Access Token từ Google.", "danger")
            return redirect(url_for('login_page'))

        userinfo_req = urllib.request.Request(
            'https://www.googleapis.com/oauth2/v3/userinfo',
            headers={'Authorization': f'Bearer {access_token}'}
        )
        with urllib.request.urlopen(userinfo_req, timeout=10) as resp:
            userinfo = json.loads(resp.read().decode('utf-8'))

        email = (userinfo.get('email') or '').strip().lower()
        name = (userinfo.get('name') or '').strip()

        if not email:
            flash("Tài khoản Google không cung cấp địa chỉ email hợp lệ.", "danger")
            return redirect(url_for('login_page'))

        if ALLOWED_EMAIL_DOMAINS:
            domain = email.split('@')[-1]
            if domain not in ALLOWED_EMAIL_DOMAINS and email not in get_all_admin_emails():
                flash(f"Vui lòng sử dụng email thuộc tên miền được phép ({', '.join(ALLOWED_EMAIL_DOMAINS)}).", "danger")
                return redirect(url_for('login_page'))

        if is_user_blocked(email):
            flash(f"Tài khoản ({email}) đã bị Quản trị viên khóa quyền truy cập hệ thống vĩnh viễn. Vui lòng liên hệ Phòng QTTB.", "danger")
            return redirect(url_for('login_page'))

        session['user_email'] = email
        session['user_name'] = name or email.split('@')[0]

        next_url = session.pop('next_url', None) or url_for('home_page')
        flash(f"Xin chào {session['user_name']} ({email})!", "success")

        # Kiểm tra nếu tài khoản cá nhân chưa xác minh thì chuyển hướng nhập Passcode
        if not is_current_user_verified():
            flash("Quý Thầy/Cô sử dụng tài khoản cá nhân (@gmail.com) vui lòng nhập Mã Passcode Giảng viên do Phòng QTTB cung cấp (chỉ nhập một lần duy nhất).", "info")
            return redirect(url_for('verify_passcode_page', next=next_url))

        return redirect(next_url)

    except Exception as e:
        flash(f"Lỗi kết nối xác thực Google OAuth: {e}", "danger")
        return redirect(url_for('login_page'))


@app.route('/logout')
def logout():
    session.clear()
    flash("Đã đăng xuất khỏi hệ thống.", "success")
    return redirect(url_for('home_page'))


@app.route('/xac-minh-giang-vien', methods=['GET', 'POST'])
def verify_passcode_page():
    """Trang xác thực mã Passcode dành cho Thầy/Cô sử dụng tài khoản Gmail cá nhân."""
    user_email = get_current_user_email()
    if not user_email:
        flash("Vui lòng đăng nhập Google trước khi thực hiện xác minh.", "warning")
        return redirect(url_for('login_page', next=request.url))

    next_url = request.args.get('next') or request.form.get('next') or url_for('home_page')

    # Nếu tài khoản đã xác minh rồi thì chuyển tiếp luôn
    if is_current_user_verified():
        flash("Tài khoản của Quý Thầy/Cô đã được xác minh thành công trước đó.", "info")
        return redirect(next_url)

    error_message = None

    if request.method == 'POST':
        passcode = (request.form.get('passcode') or '').strip()
        expected_passcode = get_teacher_passcode()

        if passcode == expected_passcode:
            conn = get_db_connection()
            user_name = get_current_user_name()
            conn.execute(
                "INSERT OR REPLACE INTO verified_users (email, full_name, verified_by, verified_at) VALUES (?, ?, 'passcode', ?)",
                (user_email.lower(), user_name, get_vn_now_iso())
            )
            conn.commit()
            conn.close()
            session['is_verified'] = True
            flash("Xác minh thành công! Quý Thầy/Cô hiện có toàn quyền đăng ký mượn phòng máy và gửi thông tin.", "success")
            return redirect(next_url)
        else:
            error_message = "Mã Passcode không chính xác! Quý Thầy/Cô vui lòng kiểm tra lại hoặc liên hệ Bộ phận Phòng máy B4.2 (Phòng QTTB) để nhận mã."

    return render_template(
        'verify_passcode.html',
        user_email=user_email,
        user_name=get_current_user_name(),
        next_url=next_url,
        error_message=error_message
    )


# ==========================================
# PHÂN HỆ USER (PUBLIC & AUTHENTICATED)
# ==========================================

def normalize_study_period_str(raw_val):
    """Chuẩn hóa giá trị Giai_Doan về chuỗi DD/MM/YYYY nếu là ngày hợp lệ."""
    dt = parse_study_period_date(raw_val)
    if dt:
        return dt.strftime('%d/%m/%Y')
    return str(raw_val).strip() if raw_val else ''


def normalize_room_code(raw_room):
    """Chuẩn hóa tên phòng (VD: 'Phòng 5.1', 'P.5.1' -> '5.1')."""
    return str(raw_room or '').replace('Phòng', '').replace('P.', '').strip()


def parse_cancellation_period_range(period_str):
    """Phân tích chuỗi Ca/Tiết báo vắng (VD: 'Tiết 1 - 5', '1-3.5', 'Ca sáng', 'Ca 2') thành khoảng tiết (start, end)."""
    s = str(period_str or '').lower().replace(',', '.').strip()
    if not s:
        return (1.0, 10.0)

    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', s)]
    if len(nums) >= 2 and 1.0 <= nums[0] <= 10.0 and 1.0 <= nums[1] <= 10.0:
        return (min(nums[0], nums[1]), max(nums[0], nums[1]))

    if 'ca 1' in s or 'ca1' in s:
        return (1.0, 3.5)
    if 'ca 2' in s or 'ca2' in s:
        return (3.5, 5.0)
    if 'ca 3' in s or 'ca3' in s:
        return (6.0, 8.5)
    if 'ca 4' in s or 'ca4' in s:
        return (8.5, 10.0)
    if 'sáng' in s or 'sang' in s:
        return (1.0, 5.0)
    if 'chiều' in s or 'chieu' in s:
        return (6.0, 10.0)

    if len(nums) == 1 and 1.0 <= nums[0] <= 10.0:
        return (nums[0], min(10.0, nums[0] + 1.0))

    return (1.0, 10.0)


def find_approved_cancellation_for_schedule(schedule_row, target_dates, approved_cancellations):
    """Kiểm tra một môn học có đơn báo vắng ĐÃ DUYỆT (status == 'Approved') vào đúng ngày và khung tiết hay không."""
    if not approved_cancellations:
        return None

    if isinstance(target_dates, datetime.date):
        date_set = {target_dates}
    else:
        date_set = {d for d in (target_dates or []) if isinstance(d, datetime.date)}
    if not date_set:
        return None

    sched_room = normalize_room_code(schedule_row['room'])
    try:
        s_start = float(schedule_row['start_period'])
        s_end = float(schedule_row['end_period'])
    except (ValueError, TypeError, KeyError):
        return None

    for c in approved_cancellations:
        if (c['status'] or '') != 'Approved':
            continue
        if normalize_room_code(c['room']) != sched_room:
            continue
        c_dt = parse_study_period_date(c['cancel_date'])
        if not c_dt or c_dt not in date_set:
            continue
        c_start, c_end = parse_cancellation_period_range(c['period'])
        if c_start < s_end and c_end > s_start:
            return c
    return None


def enrich_schedule_row(row, ref_date=None):
    """Bổ sung thông tin chu kỳ lặp (Tuần X/N, Ngày kết thúc, Trạng thái Đóng/Mở cửa) cho 1 dòng lịch học."""
    if ref_date is None:
        ref_date = get_vn_today()
    d = dict(row)
    num_weeks = int(d.get('num_weeks') or 15)
    is_ended_early = int(d.get('is_ended_early') or 0)
    ended_early_date = d.get('ended_early_date') or ''
    raw_period = d.get('study_period') or ''
    d['notes'] = (d.get('notes') or '').strip()

    start_dt = parse_study_period_date(raw_period)
    ref_monday = ref_date - datetime.timedelta(days=ref_date.weekday())

    d['num_weeks'] = num_weeks
    d['is_ended_early'] = is_ended_early
    d['ended_early_date'] = ended_early_date

    if start_dt:
        start_monday = start_dt - datetime.timedelta(days=start_dt.weekday())
        end_dt = start_monday + datetime.timedelta(days=num_weeks * 7 - 1)
        week_num = ((ref_monday - start_monday).days // 7) + 1

        d['start_date_str'] = start_dt.strftime('%d/%m/%Y')
        d['end_date_str'] = end_dt.strftime('%d/%m/%Y')
        d['week_num'] = week_num
        d['has_valid_date'] = True
        d['is_in_selected_week'] = (1 <= week_num <= num_weeks)

        # Tính tuần dừng nếu kết thúc sớm
        stopped_week = week_num
        if ended_early_date:
            early_dt = parse_study_period_date(ended_early_date)
            if early_dt:
                early_monday = early_dt - datetime.timedelta(days=early_dt.weekday())
                stopped_week = max(1, min(num_weeks, ((early_monday - start_monday).days // 7) + 1))
        d['stopped_week'] = max(1, min(num_weeks, stopped_week))

        if is_ended_early:
            d['door_status'] = 'ended_early'
            d['door_open'] = False
        elif week_num < 1:
            d['door_status'] = 'upcoming'
            d['door_open'] = False
        elif week_num > num_weeks:
            d['door_status'] = 'completed'
            d['door_open'] = False
        else:
            d['door_status'] = 'active'
            d['door_open'] = True
    else:
        d['start_date_str'] = raw_period if raw_period else 'Thường xuyên'
        d['end_date_str'] = ''
        d['week_num'] = 1
        d['stopped_week'] = 1
        d['has_valid_date'] = False
        d['is_in_selected_week'] = True
        if is_ended_early:
            d['door_status'] = 'ended_early'
            d['door_open'] = False
        else:
            d['door_status'] = 'active'
            d['door_open'] = True

    return d

def get_detailed_free_slots_data(day_of_week, ref_date=None):
    """Tính toán chi tiết các khoảng phòng trống dạng structured data cho ngày chỉ định."""
    if ref_date is None:
        ref_date = get_vn_today()
    ref_monday = ref_date - datetime.timedelta(days=ref_date.weekday())
    slot_date = ref_monday + datetime.timedelta(days=int(day_of_week) - 2)

    conn = get_db_connection()
    schedules = conn.execute(
        'SELECT * FROM schedules WHERE day_of_week = ? AND COALESCE(is_ended_early, 0) = 0 ORDER BY start_period ASC',
        (day_of_week,)
    ).fetchall()
    approved_cancellations = conn.execute(
        "SELECT * FROM cancellations WHERE status = 'Approved'"
    ).fetchall()
    conn.close()
    
    room_schedules = {room: [] for room in ROOMS_LIST}
    for row in schedules:
        enriched = enrich_schedule_row(row, ref_date=ref_date)
        # Nếu môn chưa đến tuần bắt đầu (upcoming), đã hết chu kỳ tuần lặp (completed), hoặc đã kết thúc sớm (ended_early)
        # thì giải phóng phòng trống cho ngày/tuần đang tra cứu
        if not enriched['door_open']:
            continue
        # Nếu môn học có đơn báo vắng ĐÃ DUYỆT vào đúng ngày tra cứu thì giải phóng ca đó thành phòng đóng cửa / trống
        if find_approved_cancellation_for_schedule(row, {slot_date, ref_date}, approved_cancellations):
            continue
        room = row['room']
        if room in room_schedules:
            room_schedules[room].append(row)
            
    def parse_slots(slots):
        res = []
        for s, e in slots:
            start_tiet = s + 1.0
            if e.is_integer():
                end_tiet = e
            else:
                end_tiet = e + 1.0
            st_str = f"{int(start_tiet)}" if start_tiet.is_integer() else f"{start_tiet}"
            ed_str = f"{int(end_tiet)}" if end_tiet.is_integer() else f"{end_tiet}"
            st_val = int(start_tiet) if start_tiet.is_integer() else start_tiet
            ed_val = int(end_tiet) if end_tiet.is_integer() else end_tiet
            res.append({
                'start_period': st_val,
                'end_period': ed_val,
                'label': f"Tiết {st_str} - {ed_str}"
            })
        return res

    morning = []
    afternoon = []
    
    for room, classes in room_schedules.items():
        # Sáng (0.0 đến 5.0)
        m_slots = []
        t_trong = 0.0
        for c in classes:
            start = float(c['start_period'])
            end = float(c['end_period'])
            if start > 5.0: continue
            c_start_time = start - 1.0
            c_end_time = end if end.is_integer() else float(int(end)) - 0.5
            if c_start_time > t_trong:
                if (c_start_time - t_trong) >= 2.5:
                    m_slots.append((t_trong, c_start_time))
            t_trong = max(t_trong, c_end_time)
        if 5.0 - t_trong >= 2.5:
            m_slots.append((t_trong, 5.0))
        for item in parse_slots(m_slots):
            morning.append({'room': room, **item})

        # Chiều (5.0 đến 10.0)
        a_slots = []
        t_trong = 5.0
        for c in classes:
            start = float(c['start_period'])
            end = float(c['end_period'])
            if end <= 5.0: continue
            c_start_time = max(start - 1.0, 5.0)
            c_end_time = end if end.is_integer() else float(int(end)) - 0.5
            if c_start_time > t_trong:
                if (c_start_time - t_trong) >= 2.5:
                    a_slots.append((t_trong, c_start_time))
            t_trong = max(t_trong, c_end_time)
        if 10.0 - t_trong >= 2.5:
            a_slots.append((t_trong, 10.0))
        for item in parse_slots(a_slots):
            afternoon.append({'room': room, **item})
            
    return morning, afternoon

@app.route('/')
def index():
    """Chuyển hướng đến trang chủ"""
    return redirect(url_for('home_page'))

@app.route('/lien-he')
def contact_page():
    """Trang thông tin liên hệ hỗ trợ công khai (không cần đăng nhập)"""
    return render_template('contact.html')

@app.route('/bao-cao-su-co')
@login_required
def report_page():
    return render_template('report.html')

@app.route('/submit_issue', methods=['POST'])
@login_required
def submit_issue():
    user_email = get_current_user_email()
    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        flash(f"⚠️ Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.", "danger")
        return redirect(url_for('report_page'))

    reporter_name = (request.form.get('reporter_name') or get_current_user_name() or '').strip()
    department = (request.form.get('department') or '').strip()
    room = (request.form.get('room') or '').strip()
    machine_number = (request.form.get('machine_number') or '').strip()
    issue_category = (request.form.get('issue_category') or '').strip()
    description = (request.form.get('description') or '').strip()

    if not department or not description:
        flash("⚠️ Vui lòng chọn Khoa / Đơn vị và nhập Mô tả tình trạng chi tiết (bắt buộc) trước khi gửi!", "danger")
        return redirect(url_for('report_page', room=room))
    
    conn = get_db_connection()
    try:
        conn.execute('''
        INSERT INTO issue_reports (reporter_name, department, room, machine_number, issue_category, description, status, email, created_at)
        VALUES (?, ?, ?, ?, ?, ?, 'Processing', ?, ?)
    ''', (reporter_name, department, room, machine_number, issue_category, description, user_email, get_vn_now_iso()))
        record_submission_rate_log(user_email, action_type='issue', conn=conn)
        conn.commit()
        email_suffix = notify_user_on_status_change('issue', {
            'reporter_name': reporter_name,
            'department': department,
            'room': room,
            'machine_number': machine_number,
            'issue_category': issue_category,
            'description': description,
            'email': user_email
        }, 'Processing', conn=conn)
        notify_admin_on_new_request('issue', {
            'reporter_name': reporter_name,
            'department': department,
            'room': room,
            'machine_number': machine_number,
            'issue_category': issue_category,
            'description': description,
            'email': user_email
        }, conn=conn)
        flash(f"Gửi báo cáo sự cố thành công! Bộ phận QTTB đã tiếp nhận và sẽ nhanh chóng xử lý.{email_suffix}", "request_success")
    except Exception as e:
        conn.rollback()
        flash(f"Có lỗi xảy ra: {e}", "error")
    finally:
        conn.close()
        
    return redirect(url_for('report_page'))

@app.route('/dang-ky-muon-phong')
@login_required
def booking_page():
    """Hiển thị trang chứa Form đăng ký mượn phòng."""
    return render_template('booking.html')

@app.route('/api/free-slots')
def api_free_slots():
    """API trả về danh sách chi tiết các ca phòng trống theo ngày và mốc tuần (cho sidebar & popup chọn nhanh)."""
    day = request.args.get('day', 2, type=int)
    if day < 2 or day > 7:
        day = 2
    raw_date = request.args.get('date', '').strip()
    ref_date = parse_study_period_date(raw_date) if raw_date else None
    if ref_date is None:
        ref_date = get_vn_today()

    # Tính đúng ngày của Thứ (day) trong tuần chứa ref_date
    monday_of_ref = ref_date - datetime.timedelta(days=ref_date.weekday())
    target_date = monday_of_ref + datetime.timedelta(days=day - 2)
    saturday_of_ref = monday_of_ref + datetime.timedelta(days=5)

    morning, afternoon = get_detailed_free_slots_data(day, ref_date=target_date)
    return jsonify({
        'day': day,
        'target_date': target_date.strftime('%d/%m/%Y'),
        'target_date_iso': target_date.strftime('%Y-%m-%d'),
        'week_range': f"{monday_of_ref.strftime('%d/%m/%Y')} – {saturday_of_ref.strftime('%d/%m/%Y')}",
        'morning': morning,
        'afternoon': afternoon
    })

@app.route('/trang-chu')
def home_page():
    """Hiển thị trang chủ phòng máy."""
    return render_template('home.html')

def check_room_slot_availability(conn, room, dow, req_start, req_end, ref_date, extra_pending=None):
    """
    Kiểm tra xung đột lịch phòng máy dùng chung cho cả /booking, /submit_bulk_booking và /check_conflict:
    - Đối chiếu với TKB chính khóa đang hoạt động trong tuần chứa ref_date (tự động trừ lớp đã kết thúc sớm
      và trừ lớp đã có đơn Báo vắng được duyệt đúng ngày ref_date).
    - Đối chiếu với các đơn mượn phòng đang chờ duyệt (Pending / Processing) trùng ngày/tuần và giỏ hàng extra_pending.
    """
    if dow is None or req_start is None or req_end is None:
        return {
            'is_free': False,
            'assigned_room': None,
            'free_rooms': [],
            'conflict_detail': 'Thiếu thông tin Thứ hoặc Tiết học.',
            'message': '⚠️ Vui lòng chọn đầy đủ Thứ, Tiết bắt đầu và Tiết kết thúc!'
        }
    if req_start >= req_end or req_start < 1 or req_end > 10:
        return {
            'is_free': False,
            'assigned_room': None,
            'free_rooms': [],
            'conflict_detail': 'Khung tiết không hợp lệ.',
            'message': '⚠️ Tiết học phải nằm trong khoảng 1 đến 10 và Tiết bắt đầu phải nhỏ hơn Tiết kết thúc!'
        }

    ref_date = ref_date or get_vn_today()
    # Tính đúng ngày diễn ra của Thứ (dow: 2..7) trong tuần chứa ref_date để so khớp Báo vắng đã duyệt
    monday_of_ref = ref_date - datetime.timedelta(days=ref_date.weekday())
    target_date = monday_of_ref + datetime.timedelta(days=max(0, int(dow) - 2))

    approved_cancels = conn.execute(
        "SELECT * FROM cancellations WHERE status = 'Approved' AND cancel_date = ?",
        (target_date.strftime('%Y-%m-%d'),)
    ).fetchall()

    schedules_confirmed = conn.execute(
        '''SELECT room, day_of_week, start_period, end_period, subject_name, class_code,
                  study_period, num_weeks, is_ended_early, ended_early_date
           FROM schedules
           WHERE day_of_week = ? AND COALESCE(is_ended_early, 0) = 0''',
        (int(dow),)
    ).fetchall()

    busy_entries = []
    for s in schedules_confirmed:
        enriched = enrich_schedule_row(s, ref_date=target_date)
        if not enriched['door_open']:
            continue
        # Nếu đúng ngày target_date lớp này đã duyệt báo vắng -> phòng được giải phóng (không tính trùng)
        if find_approved_cancellation_for_schedule(enriched, target_date, approved_cancels):
            continue
        busy_entries.append({
            'room': str(s['room']).strip(),
            'start_period': float(s['start_period']),
            'end_period': float(s['end_period']),
            'label': f"Lịch TKB: {s['subject_name'] or 'Đã có lớp'} (Tiết {float(s['start_period']):g}-{float(s['end_period']):g})"
        })

    schedules_pending = conn.execute(
        """SELECT room, day_of_week, start_period, end_period, subject_name, purpose, study_period
           FROM booking_requests
           WHERE day_of_week = ? AND status IN ('Pending', 'Processing')""",
        (int(dow),)
    ).fetchall()
    for p in schedules_pending:
        if is_pending_request_active_on_date(p, target_date):
            busy_entries.append({
                'room': str(p['room']).strip(),
                'start_period': float(p['start_period']),
                'end_period': float(p['end_period']),
                'label': f"Đơn chờ duyệt: {p['subject_name'] or p['purpose'] or 'Mượn phòng'} (Tiết {float(p['start_period']):g}-{float(p['end_period']):g})"
            })

    if extra_pending:
        for ex in extra_pending:
            if int(ex.get('day_of_week') or 0) == int(dow) and is_pending_request_active_on_date(ex, target_date):
                busy_entries.append({
                    'room': str(ex.get('room') or '').strip(),
                    'start_period': float(ex['start_period']),
                    'end_period': float(ex['end_period']),
                    'label': f"Môn vừa thêm trong giỏ (Tiết {float(ex['start_period']):g}-{float(ex['end_period']):g})"
                })

    free_rooms = []
    room_conflicts = {}
    for r in ROOMS_LIST:
        conflict_lbl = None
        for b in busy_entries:
            if b['room'] == r and req_start < b['end_period'] and req_end > b['start_period']:
                conflict_lbl = b['label']
                break
        if conflict_lbl is None:
            free_rooms.append(r)
        else:
            room_conflicts[r] = conflict_lbl

    day_str = f"Thứ {dow}" if int(dow) <= 7 else "Chủ Nhật"
    period_str = f"Tiết {req_start:g}-{req_end:g}"
    date_disp = target_date.strftime('%d/%m/%Y')
    req_room = (room or 'Any').strip()

    if req_room == 'Any':
        if free_rooms:
            return {
                'is_free': True,
                'assigned_room': free_rooms[0],
                'free_rooms': free_rooms,
                'conflict_detail': '',
                'message': f"Còn phòng trống: P.{free_rooms[0]}"
            }
        return {
            'is_free': False,
            'assigned_room': None,
            'free_rooms': [],
            'conflict_detail': f'Tất cả 8 phòng đều đã kín lịch ({day_str}, {period_str}).',
            'message': f"⚠️ Không thể gửi yêu cầu: {day_str} ngày {date_disp} ({period_str}) hiện tất cả 8 phòng máy đều đã kín lịch! Vui lòng chọn khung tiết hoặc ngày khác."
        }

    if req_room in free_rooms:
        return {
            'is_free': True,
            'assigned_room': req_room,
            'free_rooms': free_rooms,
            'conflict_detail': '',
            'message': f"Phòng P.{req_room} còn trống."
        }

    c_reason = room_conflicts.get(req_room, 'Đã kín lịch')
    suggest = (
        f" Gợi ý phòng còn trống cùng khung giờ: {', '.join('P.' + r for r in free_rooms)}."
        if free_rooms else
        " Hiện cả 8 phòng đều đã kín khung giờ này, vui lòng chọn ngày/tiết khác."
    )
    return {
        'is_free': False,
        'assigned_room': None,
        'free_rooms': free_rooms,
        'conflict_detail': c_reason,
        'message': f"⚠️ Phòng P.{req_room} bị trùng lịch vào {day_str} ngày {date_disp} ({period_str}) — {c_reason}.{suggest}"
    }


@app.route('/booking', methods=['POST'])
@login_required
def submit_booking():
    """Xử lý data khi User gửi form mượn phòng (có kiểm tra xung đột phòng 2 lớp)."""
    user_email = get_current_user_email()
    cfg = get_booking_status_config()
    is_admin = (get_user_admin_role(user_email) in ('super_admin', 'contributor'))
    if not cfg['enabled'] and not is_admin:
        flash(f"⚠️ Cổng đăng ký mượn phòng hiện đang tạm khóa: {cfg['notice']}", "danger")
        return redirect(url_for('booking_page'))

    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        flash(f"⚠️ Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.", "danger")
        return redirect(url_for('booking_page'))

    requester_name = request.form.get('requester_name') or get_current_user_name()
    room = (request.form.get('room') or 'Any').strip()
    day_of_week = int(request.form.get('day_of_week')) if request.form.get('day_of_week') else None
    start_period = float(request.form.get('start_period')) if request.form.get('start_period') else None
    end_period = float(request.form.get('end_period')) if request.form.get('end_period') else None
    purpose = request.form.get('purpose')
    subject_code = request.form.get('subject_code')
    class_code = request.form.get('class_code')
    subject_name = request.form.get('subject_name')
    department = request.form.get('department')
    study_period = request.form.get('study_period') or request.form.get('study_date') or ''
    software_required = request.form.get('software_required')
    
    # Validate tiết bắt đầu và kết thúc
    if start_period is None or end_period is None or day_of_week is None:
        flash("⚠️ Vui lòng chọn đầy đủ Thứ, Tiết bắt đầu và Tiết kết thúc!", "danger")
        return redirect(url_for('booking_page'))
    if start_period >= end_period:
        flash("Tiết bắt đầu phải nhỏ hơn tiết kết thúc!", "danger")
        return redirect(url_for('booking_page'))
    if start_period < 1 or end_period > 10:
        flash("Tiết phải nằm trong khoảng từ 1 đến 10!", "danger")
        return redirect(url_for('booking_page'))

    req_ref_date = parse_study_period_date(study_period) or get_vn_today()
    conn = get_db_connection()

    # Kiểm tra xung đột lịch học & đơn chờ duyệt trước khi lưu (Chặn tuyệt đối gửi đơn trùng lịch)
    avail = check_room_slot_availability(conn, room, day_of_week, start_period, end_period, ref_date=req_ref_date)
    if not avail['is_free']:
        conn.close()
        flash(avail['message'], "danger")
        return redirect(url_for('booking_page'))
    if room == 'Any' and avail['assigned_room']:
        room = avail['assigned_room']

    conn.execute('''
        INSERT INTO booking_requests (requester_name, room, day_of_week, start_period, end_period, purpose, subject_code, class_code, subject_name, department, study_period, software_required, status, email, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Processing', ?, ?)
    ''', (requester_name, room, day_of_week, start_period, end_period, purpose, subject_code, class_code, subject_name, department, study_period, software_required, user_email, get_vn_now_iso()))
    record_submission_rate_log(user_email, action_type='booking', conn=conn)
    conn.commit()
    email_suffix = notify_user_on_status_change('booking', {
        'requester_name': requester_name,
        'room': room,
        'day_of_week': day_of_week,
        'start_period': start_period,
        'end_period': end_period,
        'purpose': purpose,
        'subject_code': subject_code,
        'class_code': class_code,
        'subject_name': subject_name,
        'department': department,
        'study_period': study_period,
        'software_required': software_required,
        'email': user_email
    }, 'Processing', conn=conn)
    notify_admin_on_new_request('booking', {
        'requester_name': requester_name,
        'room': room,
        'day_of_week': day_of_week,
        'start_period': start_period,
        'end_period': end_period,
        'purpose': purpose,
        'subject_code': subject_code,
        'class_code': class_code,
        'subject_name': subject_name,
        'department': department,
        'study_period': study_period,
        'software_required': software_required,
        'email': user_email
    }, conn=conn)
    conn.close()
    
    flash(f"Gửi yêu cầu mượn phòng thành công! Hệ thống đã tiếp nhận yêu cầu.{email_suffix}", "request_success")
    return redirect(url_for('booking_page'))

def is_pending_request_active_on_date(pending_row, ref_date):
    """Kiểm tra yêu cầu đang chờ duyệt (Pending) có trùng giai đoạn tuần với ngày đăng ký mới hay không."""
    if not ref_date:
        return True
    p_dt = parse_study_period_date(pending_row['study_period'] if 'study_period' in pending_row.keys() else '')
    if not p_dt:
        return True
    p_monday = p_dt - datetime.timedelta(days=p_dt.weekday())
    ref_monday = ref_date - datetime.timedelta(days=ref_date.weekday())
    week_diff = ((ref_monday - p_monday).days // 7) + 1
    return 1 <= week_diff <= 15

@app.route('/submit_bulk_booking', methods=['POST'])
@login_required
def submit_bulk_booking():
    """Xử lý data khi User gửi giỏ hàng đăng ký (nhiều môn)."""
    user_email = get_current_user_email()
    cfg = get_booking_status_config()
    is_admin = (get_user_admin_role(user_email) in ('super_admin', 'contributor'))
    if not cfg['enabled'] and not is_admin:
        return jsonify({
            'success': False,
            'booking_closed': True,
            'message': f"⚠️ Cổng đăng ký mượn phòng hiện đang tạm khóa: {cfg['notice']}"
        }), 403

    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        return jsonify({
            'success': False,
            'rate_limited': True,
            'message': f'⚠️ Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.'
        }), 429

    data = request.get_json()
    if not data or not isinstance(data, list):
        return jsonify({'success': False, 'message': 'Dữ liệu không hợp lệ'}), 400
    
    conn = get_db_connection()
    
    # 1. KIỂM TRA TRÙNG LỊCH VÀ TỰ ĐỘNG SẮP XẾP PHÒNG THEO ĐÚNG NGÀY/GIAI ĐOẠN CỦA TỪNG MÔN
    cart_assigned = []

    for item in data:
        room = (item.get('room') or 'Any').strip()
        try:
            dow = int(item.get('day_of_week'))
            req_start = float(item.get('start_period'))
            req_end = float(item.get('end_period'))
        except (ValueError, TypeError):
            conn.close()
            return jsonify({'success': False, 'message': 'Dữ liệu thời gian không hợp lệ'}), 400

        raw_item_date = item.get('study_period') or item.get('study_date') or ''
        item_ref_date = parse_study_period_date(raw_item_date) or get_vn_today()
        subject_name = item.get('subject_name', 'Môn học')

        avail = check_room_slot_availability(
            conn, room, dow, req_start, req_end,
            ref_date=item_ref_date, extra_pending=cart_assigned
        )
        if not avail['is_free']:
            conn.close()
            error_msg = f"Môn '{subject_name}': {avail['message']}"
            return jsonify({'success': False, 'message': error_msg}), 200

        # Gán phòng tự động nếu chọn 'Any'
        if room == 'Any' and avail['assigned_room']:
            item['room'] = avail['assigned_room']

        # Thêm ca này vào danh sách cart_assigned để môn tiếp theo trong giỏ hàng không được xếp đè vào đây
        cart_assigned.append({
            'room': item['room'],
            'day_of_week': dow,
            'start_period': req_start,
            'end_period': req_end,
            'study_period': raw_item_date
        })

    # 2. TIẾN HÀNH LƯU VÀO DATABASE
    default_name = get_current_user_name()
    email_suffix = ""
    try:
        for item in data:
            req_name = item.get('requester_name') or default_name
            conn.execute('''
                INSERT INTO booking_requests (
                    requester_name, room, day_of_week, start_period, end_period, purpose, 
                    subject_code, class_code, subject_name, department, study_period, software_required, 
                    status, email, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Processing', ?, ?)
            ''', (
                req_name, 
                item.get('room'), 
                int(item.get('day_of_week')),
                float(item.get('start_period')), 
                float(item.get('end_period')), 
                item.get('purpose'), 
                item.get('subject_code'), 
                item.get('class_code'), 
                item.get('subject_name'), 
                item.get('department'), 
                item.get('study_period'), 
                item.get('software_required'),
                user_email,
                get_vn_now_iso()
            ))
        record_submission_rate_log(user_email, action_type='bulk_booking', conn=conn)
        conn.commit()
        for item in data:
            email_suffix = notify_user_on_status_change('booking', {
                'requester_name': item.get('requester_name') or default_name,
                'room': item.get('room'),
                'day_of_week': int(item.get('day_of_week')),
                'start_period': float(item.get('start_period')),
                'end_period': float(item.get('end_period')),
                'purpose': item.get('purpose'),
                'subject_code': item.get('subject_code'),
                'class_code': item.get('class_code'),
                'subject_name': item.get('subject_name'),
                'department': item.get('department'),
                'study_period': item.get('study_period'),
                'software_required': item.get('software_required'),
                'email': user_email
            }, 'Processing', conn=conn)
        notify_admin_on_new_request('bulk_booking', {
            'requester_name': (data[0].get('requester_name') if data else default_name) or default_name,
            'department': (data[0].get('department') if data else 'Đơn vị') or 'Đơn vị',
            'email': user_email,
            'items': data
        }, conn=conn)
    except Exception as e:
        conn.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500
    finally:
        conn.close()
    
    flash(f"Gửi danh sách yêu cầu mượn phòng thành công! Hệ thống đã tiếp nhận yêu cầu.{email_suffix}", "request_success")
    return jsonify({'success': True, 'redirect_url': url_for('booking_page')})

@app.route('/check_conflict', methods=['POST'])
def check_conflict():
    data = request.get_json(silent=True) or {}
    room = (data.get('room') or 'Any').strip()
    try:
        dow = int(data.get('day_of_week'))
        req_start = float(data.get('start_period'))
        req_end = float(data.get('end_period'))
    except (ValueError, TypeError):
        return jsonify({
            'is_free': False,
            'assigned_room': None,
            'free_rooms': [],
            'message': '⚠️ Vui lòng chọn đầy đủ Thứ, Tiết bắt đầu và Tiết kết thúc hợp lệ!'
        })

    raw_req_date = data.get('study_period') or data.get('study_date') or ''
    req_ref_date = parse_study_period_date(raw_req_date) or get_vn_today()

    conn = get_db_connection()
    avail = check_room_slot_availability(conn, room, dow, req_start, req_end, ref_date=req_ref_date)
    conn.close()
    return jsonify(avail)

@app.route('/thong-bao-nghi')
@login_required
def cancellation_page():
    """Hiển thị trang thông báo nghỉ gấp."""
    return render_template('cancellation.html')

@app.route('/submit-cancellation', methods=['POST'])
@login_required
def submit_cancellation():
    """Xử lý data khi giáo viên báo nghỉ gấp."""
    user_email = get_current_user_email()
    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        flash(f"⚠️ Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.", "danger")
        return redirect(url_for('cancellation_page'))

    teacher_name = (request.form.get('teacher_name') or get_current_user_name() or '').strip()
    department = (request.form.get('department') or '').strip()
    room = (request.form.get('room') or '').strip()
    cancel_date = (request.form.get('cancel_date') or '').strip()
    period = (request.form.get('period') or '').strip()
    reason = (request.form.get('reason') or '').strip()

    if not department or not cancel_date or not room or not period:
        flash("⚠️ Vui lòng điền đầy đủ Ngày vắng, Phòng, Ca/Tiết và Khoa / Đơn vị!", "danger")
        return redirect(url_for('cancellation_page'))

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO cancellations (teacher_name, department, room, cancel_date, period, reason, status, email, created_at)
        VALUES (?, ?, ?, ?, ?, ?, 'Processing', ?, ?)
    ''', (teacher_name, department, room, cancel_date, period, reason, user_email, get_vn_now_iso()))
    record_submission_rate_log(user_email, action_type='cancellation', conn=conn)
    conn.commit()
    email_suffix = notify_user_on_status_change('cancellation', {
        'teacher_name': teacher_name,
        'department': department,
        'room': room,
        'cancel_date': cancel_date,
        'period': period,
        'reason': reason,
        'email': user_email
    }, 'Processing', conn=conn)
    notify_admin_on_new_request('cancellation', {
        'teacher_name': teacher_name,
        'department': department,
        'room': room,
        'cancel_date': cancel_date,
        'period': period,
        'reason': reason,
        'email': user_email
    }, conn=conn)
    conn.close()
    
    flash(f"Gửi thông báo nghỉ thành công! Hệ thống đã tiếp nhận và chuyển thông tin tới Phòng QTTB.{email_suffix}", "request_success")
    return redirect(url_for('cancellation_page'))

# ==========================================
# PHÂN HỆ ADMIN (PROTECTED)
# ==========================================

@app.route('/admin/login')
@app.route('/admin')
def redirect_to_admin():
    if not get_current_user_email():
        return redirect(url_for('login_page', next=url_for('admin_panel')))
    return redirect(url_for('admin_panel'))

@app.route('/admin/panel')
@admin_required
def admin_panel():
    """Trang quản trị (Dashboard): Chỉ Admin mới vào được."""
    conn = get_db_connection()
    today = get_vn_today()

    # 1. Lấy toàn bộ danh sách yêu cầu mượn phòng (ưu tiên Đã tiếp nhận lên đầu, lưu vết các yêu cầu đã xử lý)
    booking_requests = conn.execute("""
        SELECT * FROM booking_requests
        ORDER BY CASE status WHEN 'Processing' THEN 0 WHEN 'Pending' THEN 0 WHEN 'Approved' THEN 1 ELSE 2 END, id DESC
    """).fetchall()
    pending_requests = [r for r in booking_requests if r['status'] in ('Pending', 'Processing')]

    # 2. Lấy danh sách lịch học hiện tại (để hiển thị trong bảng quản lý) và bổ sung thông tin chu kỳ tuần
    raw_schedules = conn.execute("SELECT * FROM schedules ORDER BY room ASC, day_of_week ASC, start_period ASC").fetchall()
    all_enriched_schedules = [enrich_schedule_row(r, ref_date=today) for r in raw_schedules]

    schedule_filter = request.args.get('schedule_filter', 'all')
    active_list = [s for s in all_enriched_schedules if s['door_open']]
    locked_list = [s for s in all_enriched_schedules if not s['door_open']]
    schedule_counts = {
        'all': len(all_enriched_schedules),
        'active': len(active_list),
        'locked': len(locked_list)
    }
    if schedule_filter == 'active':
        current_schedules = active_list
    elif schedule_filter == 'locked':
        current_schedules = locked_list
    else:
        current_schedules = all_enriched_schedules

    # 3. Lấy dữ liệu hiển thị dạng Lưới theo tuần (Chế độ Google Calendar)
    rooms = ROOMS_LIST
    selected_room = request.args.get('room', '5.1')

    raw_tt_date = request.args.get('timetable_date', '').strip()
    selected_date = parse_study_period_date(raw_tt_date) if raw_tt_date else today
    if not selected_date:
        selected_date = today

    monday_date = selected_date - datetime.timedelta(days=selected_date.weekday())
    saturday_date = monday_date + datetime.timedelta(days=5)
    prev_week_date_str = (monday_date - datetime.timedelta(days=7)).strftime('%Y-%m-%d')
    next_week_date_str = (monday_date + datetime.timedelta(days=7)).strftime('%Y-%m-%d')
    timetable_date_str = selected_date.strftime('%Y-%m-%d')
    timetable_date_display = selected_date.strftime('%d/%m/%Y')
    today_date_str = today.strftime('%Y-%m-%d')
    week_range_label = f"Thứ Hai {monday_date.strftime('%d/%m')} – Thứ Bảy {saturday_date.strftime('%d/%m/%Y')}"

    day_headers = {}
    for d in range(2, 8):
        d_date = monday_date + datetime.timedelta(days=d - 2)
        day_headers[d] = {
            'date_str': d_date.strftime('%d/%m/%Y'),
            'short_date': d_date.strftime('%d/%m'),
            'is_today': (d_date == today),
            'date_obj': d_date
        }

    cancellations = conn.execute("SELECT * FROM cancellations ORDER BY created_at DESC").fetchall()
    approved_cancellations = [c for c in cancellations if (c['status'] or '') == 'Approved']
    pending_cancellations = [c for c in cancellations if (c['status'] or '') in ('Pending', 'Processing')]
    issues = conn.execute("SELECT * FROM issue_reports ORDER BY created_at DESC").fetchall()
    pending_issues = [i for i in issues if (i['status'] or '') != 'Resolved']

    schedules_grid = conn.execute('SELECT * FROM schedules WHERE room = ? ORDER BY start_period ASC', (selected_room,)).fetchall()
    week_data = {day: [] for day in range(2, 8)}

    for row in schedules_grid:
        day = row['day_of_week']
        if day in week_data:
            enriched = enrich_schedule_row(row, ref_date=monday_date)
            # Chỉ hiển thị trên Thời khóa biểu tuần này nếu học phần nằm trong chu kỳ lặp 1..num_weeks của tuần đang chọn
            if not enriched['is_in_selected_week']:
                continue

            col_date = day_headers[day]['date_obj']
            cancel_match = find_approved_cancellation_for_schedule(enriched, col_date, approved_cancellations)
            enriched['is_cancelled_on_date'] = bool(cancel_match)
            enriched['cancel_date_str'] = col_date.strftime('%d/%m/%Y')
            enriched['cancel_teacher'] = (cancel_match['teacher_name'] or '') if cancel_match else ''
            enriched['cancel_reason'] = (cancel_match['reason'] or '') if cancel_match else ''

            start = float(enriched['start_period'])
            end = float(enriched['end_period'])

            start_time = start - 1.0
            if end.is_integer():
                end_time = end
            else:
                end_time = float(int(end)) - 0.5

            top_pct = start_time / 10 * 100
            height_pct = (end_time - start_time) / 10 * 100

            week_data[day].append({
                'data': enriched,
                'top': top_pct,
                'height': height_pct
            })

    # 4. Tính toán số liệu thống kê cho Tab 📊 Dashboard & B42Lab NetAgent
    ak_row = conn.execute("SELECT value FROM system_settings WHERE key = 'netagent_key'").fetchone()
    netagent_key = ak_row['value'] if (ak_row and ak_row['value']) else "b42lab-secret-2026"

    router_cfg_rows = conn.execute(
        "SELECT key, value FROM system_settings WHERE key IN ('router_admin_user', 'router_admin_pass', 'router_default_port', 'airpro_admin_user', 'airpro_admin_pass', 'airpro_default_port', 'pc_mac_ouis')"
    ).fetchall()
    router_cfg_map = {row['key']: (row['value'] or '') for row in router_cfg_rows}
    router_admin_user = router_cfg_map.get('router_admin_user') or 'admin'
    router_admin_pass_set = bool(decrypt_router_secret(router_cfg_map.get('router_admin_pass') or ''))
    router_default_port = int(router_cfg_map.get('router_default_port') or 443)
    airpro_admin_user = router_cfg_map.get('airpro_admin_user') or 'admin'
    airpro_admin_pass_set = bool(decrypt_router_secret(router_cfg_map.get('airpro_admin_pass') or ''))
    airpro_default_port = int(router_cfg_map.get('airpro_default_port') or 80)
    pc_mac_ouis = router_cfg_map.get('pc_mac_ouis') or '4C:D7:17,00:68:EB,80:E8:2C'
    ca_times = get_ca_time_config(conn)

    net_rows = conn.execute("SELECT * FROM room_network_status").fetchall()
    net_map = {row['room']: dict(row) for row in net_rows}

    # Đếm số ca học theo từng phòng (chỉ tính các lớp đang mở tuần này, không cộng lớp khóa và loại trùng slot ca)
    room_stats = {}
    max_room_sessions = 24
    active_slot_set = set()
    day_slot_sets = {d: set() for d in range(2, 8)}

    for r in rooms:
        r_active = [s for s in all_enriched_schedules if s['room'] == r and s['door_open']]
        r_locked = [s for s in all_enriched_schedules if s['room'] == r and not s['door_open']]
        r_active_ca = sum(len(get_schedule_ca_slots(s['start_period'], s['end_period'])) for s in r_active)
        r_locked_ca = sum(len(get_schedule_ca_slots(s['start_period'], s['end_period'])) for s in r_locked)
        r_total_ca = r_active_ca + r_locked_ca
        if r_total_ca > max_room_sessions:
            max_room_sessions = r_total_ca
        for s in r_active:
            dow = int(s['day_of_week'])
            for slot in get_schedule_ca_slots(s['start_period'], s['end_period']):
                active_slot_set.add((r, dow, slot))
                if dow in day_slot_sets:
                    day_slot_sets[dow].add((r, slot))
        room_stats[r] = {
            'active': r_active_ca,
            'locked': r_locked_ca,
            'total': r_total_ca
        }

    total_ca_used = len(active_slot_set)
    day_ca_used = {d: len(day_slot_sets[d]) for d in range(2, 8)}

    for r in rooms:
        room_stats[r]['height_pct'] = int(round((room_stats[r]['total'] / max_room_sessions) * 85)) if room_stats[r]['total'] > 0 else 8

    # Công suất lấp đầy chuẩn (8 phòng x 24 ca/tuần = 192 ca/tuần; 1 ngày = 32 ca/toàn trường)
    utilization_pct = round((total_ca_used / 192.0) * 100, 2) if total_ca_used > 0 else 0
    peak_dow = max(day_ca_used, key=day_ca_used.get) if total_ca_used > 0 else 2
    peak_dow_pct = min(100, int(round((day_ca_used[peak_dow] / 32.0) * 100))) if total_ca_used > 0 else 0

    # Phân bổ theo Khoa / Đơn vị (Tự động nhận diện động & tính theo Số ca chuẩn 2.5 tiết)
    dept_map = clean_and_group_departments(all_enriched_schedules)
    dept_totals = {}
    for s in all_enriched_schedules:
        raw_dept = (s.get('department') or '').strip()
        label = dept_map.get(raw_dept, 'Khác')
        num_ca = len(get_schedule_ca_slots(s['start_period'], s['end_period']))
        dept_totals[label] = dept_totals.get(label, 0) + num_ca
    sorted_depts = sorted(dept_totals.items(), key=lambda x: (-x[1], x[0]))

    total_sched_ca = max(1, total_ca_used)
    palette = [
        '#2563eb',  # Xanh dương
        '#10b981',  # Xanh lá
        '#f59e0b',  # Cam vàng
        '#8b5cf6',  # Tím
        '#06b6d4',  # Xanh ngọc
        '#ec4899',  # Hồng
        '#f97316',  # Cam đậm
        '#14b8a6',  # Teal
        '#ef4444',  # Đỏ
        '#64748b',  # Xám xanh
    ]

    dept_items = []
    gradient_stops = []
    current_deg = 0.0

    for idx, (label, count) in enumerate(sorted_depts):
        color = palette[idx % len(palette)]
        pct = max(1, int(round((count / total_sched_ca) * 100))) if count > 0 else 0
        deg_span = (count / total_sched_ca) * 360.0
        next_deg = 360.0 if idx == len(sorted_depts) - 1 else (current_deg + deg_span)
        gradient_stops.append(f"{color} {current_deg:.1f}deg {next_deg:.1f}deg")
        current_deg = next_deg

        dept_items.append({
            'name': label,
            'count': count,
            'pct': pct,
            'color': color
        })

    donut_gradient = f"conic-gradient({', '.join(gradient_stops)})" if gradient_stops else "conic-gradient(#e2e8f0 0deg 360deg)"

    # Trạng thái trực tiếp 8 phòng hôm nay & Lịch Mở/Khóa cửa hôm nay
    today_dow = today.weekday() + 2  # Thứ 2 = 2 .. Chủ nhật = 8
    display_dow = today_dow if 2 <= today_dow <= 7 else 2
    today_monday = today - datetime.timedelta(days=today.weekday())
    display_target_date = today_monday + datetime.timedelta(days=display_dow - 2)
    active_check_dates = {today, display_target_date}

    pending_issues_by_room = {r: 0 for r in rooms}
    for iss in issues:
        if iss['status'] != 'Resolved':
            r_code = str(iss['room']).strip()
            if r_code in pending_issues_by_room:
                pending_issues_by_room[r_code] += 1

    room_live_cards = []
    online_rooms_count = 0
    offline_rooms_list = []
    open_active_count = 0
    lan_idle_count = 0
    closed_cb_count = 0
    last_net_update = ''

    for r in rooms:
        r_today_classes = [s for s in all_enriched_schedules if s['room'] == r and int(s['day_of_week']) == display_dow and s['is_in_selected_week']]

        # Nhãn hoạt động trên thẻ Live Status 8 phòng (xét cả báo vắng đã duyệt trong ngày)
        open_today = []
        cancelled_today = []
        ended_today = []
        for s in r_today_classes:
            if not s['door_open']:
                ended_today.append(s)
            elif find_approved_cancellation_for_schedule(s, active_check_dates, approved_cancellations):
                cancelled_today.append(s)
            else:
                open_today.append(s)

        if cancelled_today and not open_today:
            c0 = cancelled_today[0]
            activity_label = f"Khóa cửa (Báo vắng T.{c0['start_period']:g}-{c0['end_period']:g})"
            activity_class = "text-danger fw-semibold"
        elif open_today:
            first_c = open_today[0]
            subj = first_c['subject_name']
            if len(subj) > 20:
                subj = subj[:19] + "…"
            suffix = " (Có ca vắng)" if cancelled_today else ""
            activity_label = f"T.{first_c['start_period']:g}-{first_c['end_period']:g}: {subj}{suffix}"
            activity_class = "text-primary fw-semibold"
        elif ended_today:
            activity_label = "Khóa cửa (Đã KT sớm)"
            activity_class = "text-secondary"
        else:
            activity_label = f"Trống lịch Thứ {display_dow}"
            activity_class = "text-muted"

        net_info = net_map.get(r, {'target_ip': '8.8.8.8', 'status': 'online', 'ping_ms': 12, 'updated_at': ''})
        net_status = net_info.get('status') or 'online'
        net_ping = net_info.get('ping_ms')
        if net_info.get('updated_at'):
            last_net_update = net_info['updated_at']

        if net_status == 'online':
            online_rooms_count += 1
        else:
            offline_rooms_list.append(f"P.{r}")

        r_model = net_info.get('router_model') or DEFAULT_ROOM_MODELS.get(r, 'GWN7062G')
        r_port = int(net_info.get('https_port') or 443)
        r_lan = net_info.get('lan_ip') or DEFAULT_LAN_SUBNETS.get(r, '192.168.1.1')
        r_state = net_info.get('room_state') or ('wan_ping_only' if net_status == 'online' else 'offline')
        r_state_lbl = net_info.get('room_state_label') or (f"Ping WAN Online ({net_ping or 12}ms)" if net_status == 'online' else 'Mất kết nối WAN')
        if r_state == 'open_active':
            open_active_count += 1
        elif r_state == 'lan_up_idle':
            lan_idle_count += 1
        elif r_state == 'closed_cb_off':
            closed_cb_count += 1

        room_live_cards.append({
            'room': r,
            'activity_label': activity_label,
            'activity_class': activity_class,
            'live_session': get_live_room_session_summary(conn, r),
            'issue_count': pending_issues_by_room.get(r, 0),
            'target_ip': net_info.get('target_ip') or '8.8.8.8',
            'https_port': r_port,
            'router_model': r_model,
            'lan_ip': r_lan,
            'room_state': r_state,
            'room_state_label': r_state_lbl,
            'online_clients': int(net_info.get('online_clients') or 0),
            'arp_count': int(net_info.get('arp_count') or 0),
            'rx_rate_str': format_rate_human(net_info.get('rx_rate_bps') or 0),
            'tx_rate_str': format_rate_human(net_info.get('tx_rate_bps') or 0),
            'total_rx_str': format_bytes_human(net_info.get('total_rx_bytes') or 0),
            'cpu_usage': int(net_info.get('cpu_usage') or 0),
            'mem_usage': int(net_info.get('mem_usage') or 0),
            'temp_c': int(net_info.get('temp_c') or 0),
            'net_status': net_status,
            'ping_ms': net_ping,
            'updated_at': net_info.get('updated_at') or ''
        })

    # Gom nhóm các khung tiết Không học / Đóng cửa hôm nay (Ca Sáng & Ca Chiều)
    today_m_free, today_a_free = get_detailed_free_slots_data(display_dow, ref_date=today)

    def _fmt_p_vn(val):
        f = float(val)
        return str(int(f)) if f.is_integer() else str(f).replace('.', ',')

    def _build_closed_groups(slot_items, is_morning=True):
        grouped = {}
        for item in slot_items:
            st = float(item['start_period'])
            ed = float(item['end_period'])
            key = (st, ed)
            room_label = f"P.{item['room']}"
            if room_label not in grouped.setdefault(key, []):
                grouped[key].append(room_label)

        sorted_keys = sorted(grouped.keys(), key=lambda k: (1 if (k[1] - k[0]) >= 4.0 else 0, k[0], k[1]))
        result = []
        for st, ed in sorted_keys:
            period_code = f"T{_fmt_p_vn(st)} - {_fmt_p_vn(ed)}"
            if is_morning:
                if st == 1.0 and ed == 5.0:
                    note = "(Đóng nguyên buổi sáng)"
                elif st == 1.0:
                    note = "(Đóng nửa đầu ca sáng)"
                else:
                    note = "(Đóng nửa sau ca sáng)"
            else:
                if st == 6.0 and ed == 10.0:
                    note = "(Đóng nguyên buổi chiều)"
                elif st == 6.0:
                    note = "(Đóng nửa đầu ca chiều)"
                else:
                    note = "(Đóng nửa sau ca chiều)"
            result.append({
                'period_code': period_code,
                'rooms': grouped[(st, ed)],
                'rooms_str': ', '.join(grouped[(st, ed)]),
                'note': note
            })
        return result

    morning_closed_groups = _build_closed_groups(today_m_free, is_morning=True)
    afternoon_closed_groups = _build_closed_groups(today_a_free, is_morning=False)

    dashboard_stats = {
        'room_stats': room_stats,
        'total_ca_used': total_ca_used,
        'total_ca_free': max(0, 192 - total_ca_used),
        'utilization_pct': utilization_pct,
        'peak_dow': peak_dow,
        'peak_dow_pct': peak_dow_pct,
        'dept_items': dept_items,
        'donut_gradient': donut_gradient,
        'room_live_cards': room_live_cards,
        'display_dow': display_dow,
        'morning_closed_groups': morning_closed_groups,
        'afternoon_closed_groups': afternoon_closed_groups,
        'online_rooms_count': online_rooms_count,
        'offline_rooms_list': offline_rooms_list,
        'open_active_count': open_active_count,
        'lan_idle_count': lan_idle_count,
        'closed_cb_count': closed_cb_count,
        'last_net_update': last_net_update,
        'netagent_key': netagent_key,
        'router_admin_user': router_admin_user,
        'router_admin_pass_set': router_admin_pass_set,
        'router_default_port': router_default_port,
        'airpro_admin_user': airpro_admin_user,
        'airpro_admin_pass_set': airpro_admin_pass_set,
        'airpro_default_port': airpro_default_port,
        'pc_mac_ouis': pc_mac_ouis,
        'ca_times': ca_times
    }

    semester_summary = summarize_available_semesters(raw_schedules)

    # 5. Dữ liệu Quản lý Lịch trình & Chấm công Tăng ca (OT)
    ot_month = request.args.get('ot_month', 'all').strip()
    ot_filter_status = request.args.get('ot_status', 'all').strip()

    month_query = conn.execute("SELECT DISTINCT substr(ot_date, 1, 7) as m FROM overtime_records WHERE ot_date IS NOT NULL AND length(ot_date) >= 7 ORDER BY m DESC").fetchall()
    available_ot_months = [row['m'] for row in month_query if row['m']]
    current_month_str = today.strftime('%Y-%m')
    if current_month_str not in available_ot_months:
        available_ot_months.append(current_month_str)
        available_ot_months.sort(reverse=True)

    if not ot_month:
        ot_month = 'all'

    if ot_month == 'all':
        all_ot_rows = conn.execute("SELECT * FROM overtime_records ORDER BY ot_date DESC, id DESC").fetchall()
    else:
        all_ot_rows = conn.execute("SELECT * FROM overtime_records WHERE ot_date LIKE ? ORDER BY ot_date DESC, id DESC", (f"{ot_month}%",)).fetchall()

    ot_total_hours = sum(float(r['hours'] or 0) for r in all_ot_rows)
    ot_completed_hours = sum(float(r['hours'] or 0) for r in all_ot_rows if r['status'] == 'Completed')
    ot_completed_count = sum(1 for r in all_ot_rows if r['status'] == 'Completed')
    ot_pending_count = sum(1 for r in all_ot_rows if r['status'] == 'Pending')
    ot_staff_set = set(r['staff_name'] for r in all_ot_rows if r['staff_name'])

    if ot_filter_status == 'Completed':
        display_ot_rows = [r for r in all_ot_rows if r['status'] == 'Completed']
    elif ot_filter_status == 'Pending':
        display_ot_rows = [r for r in all_ot_rows if r['status'] == 'Pending']
    else:
        display_ot_rows = all_ot_rows

    ot_data = {
        'records': display_ot_rows,
        'selected_month': ot_month,
        'selected_status': ot_filter_status,
        'available_months': available_ot_months,
        'total_hours': round(ot_total_hours, 1),
        'completed_hours': round(ot_completed_hours, 1),
        'completed_count': ot_completed_count,
        'pending_count': ot_pending_count,
        'staff_count': len(ot_staff_set)
    }

    # 6. Dữ liệu Tab Nhật ký công việc (Work Log) & Checklist Deploy 8 Phòng Máy (SOP)
    all_work_logs = conn.execute("SELECT * FROM work_logs ORDER BY work_date DESC, id DESC").fetchall()
    wl_total = len(all_work_logs)
    wl_completed = sum(1 for r in all_work_logs if r['status'] == 'completed')
    wl_in_progress = wl_total - wl_completed

    enriched_work_logs = []
    for r in all_work_logs:
        d = dict(r)
        d['duration_info'] = calculate_worklog_duration(d.get('work_date'), d.get('completed_date'), d.get('status'))
        enriched_work_logs.append(d)

    worklog_data = {
        'records': enriched_work_logs,
        'total_count': wl_total,
        'completed_count': wl_completed,
        'in_progress_count': wl_in_progress
    }

    # Chuẩn bị dữ liệu Checklist Deploy 8 Phòng Máy
    default_campaign = "HK1 (2026-2027) - Deploy Hệ thống chuẩn"
    camp_rows = conn.execute(
        "SELECT campaign_name FROM deployment_checklists GROUP BY campaign_name ORDER BY MAX(id) DESC"
    ).fetchall()
    campaigns = [r['campaign_name'] for r in camp_rows if r['campaign_name']]
    if not campaigns:
        now_short = get_vn_now_str('%H:%M %d/%m/%Y')
        for r_code in rooms:
            conn.execute('''
                INSERT OR IGNORE INTO deployment_checklists (campaign_name, room, checked_steps, notes, updated_by, updated_at)
                VALUES (?, ?, '[]', '', 'Admin', ?)
            ''', (default_campaign, r_code, now_short))
        conn.commit()
        campaigns = [default_campaign]

    selected_campaign = request.args.get('deploy_campaign', '').strip()
    if not selected_campaign or selected_campaign not in campaigns:
        selected_campaign = campaigns[0]

    # Đảm bảo đủ 8 phòng cho đợt đang chọn
    now_short = get_vn_now_str('%H:%M %d/%m/%Y')
    for r_code in rooms:
        conn.execute('''
            INSERT OR IGNORE INTO deployment_checklists (campaign_name, room, checked_steps, notes, updated_by, updated_at)
            VALUES (?, ?, '[]', '', 'Admin', ?)
        ''', (selected_campaign, r_code, now_short))
    conn.commit()

    deploy_rows = conn.execute(
        "SELECT * FROM deployment_checklists WHERE campaign_name = ?",
        (selected_campaign,)
    ).fetchall()

    room_deploy_map = {}
    for dr in deploy_rows:
        try:
            parsed_steps = json.loads(dr['checked_steps'] or '[]')
            if not isinstance(parsed_steps, list):
                parsed_steps = []
        except Exception:
            parsed_steps = []
        room_deploy_map[dr['room']] = {
            'room': dr['room'],
            'checked': parsed_steps,
            'notes': dr['notes'] or '',
            'updated_by': dr['updated_by'] or 'Admin',
            'updated_at': dr['updated_at'] or now_short
        }

    for r_code in rooms:
        if r_code not in room_deploy_map:
            room_deploy_map[r_code] = {
                'room': r_code,
                'checked': [],
                'notes': '',
                'updated_by': 'Admin',
                'updated_at': now_short
            }

    deploy_data = {
        'campaigns': campaigns,
        'selected_campaign': selected_campaign,
        'room_map': room_deploy_map,
        'subview': request.args.get('wl_view', 'daily').strip()
    }

    email_config = get_email_settings(conn=conn)

    # Passcode, Danh sách Giảng viên Gmail đã xác minh, Danh sách Tài khoản bị khóa & Phân quyền Quản trị
    teacher_passcode = get_teacher_passcode(conn=conn)
    verified_users = conn.execute("SELECT * FROM verified_users ORDER BY id DESC").fetchall()
    blocked_users = conn.execute("SELECT * FROM blocked_users ORDER BY id DESC").fetchall()
    blocked_emails = [row['email'].strip().lower() for row in blocked_users if row['email']]
    admin_permissions = get_admin_permissions_list(conn=conn)

    # Quản lý Kho & Tuổi thọ Thiết bị (2 phần: Đang dùng tại phòng & Kho thiết bị dự phòng)
    raw_assets = conn.execute("SELECT * FROM equipment_assets ORDER BY mode ASC, room ASC, category ASC, id DESC").fetchall()
    in_use_assets = []
    spare_assets = []
    expiring_count = 0
    low_stock_count = 0
    for a in raw_assets:
        item = dict(a)
        qty = max(0, int(item.get('quantity') or 0))
        min_st = max(0, int(item.get('min_stock') or 0))
        life_yrs = max(0.5, float(item.get('lifespan_years') or 5.0))
        p_dt = parse_study_period_date(item.get('purchase_date') or '')
        if p_dt:
            age_days = max(0, (today - p_dt).days)
            age_yrs = round(age_days / 365.25, 1)
            rem_yrs = round(life_yrs - age_yrs, 1)
            life_pct = min(100, int(round((age_yrs / life_yrs) * 100)))
            if rem_yrs <= 0:
                life_status = 'expired'
            elif life_pct >= 80 or rem_yrs <= 0.5:
                life_status = 'expiring'
            else:
                life_status = 'ok'
        else:
            age_yrs = None
            rem_yrs = None
            life_pct = 0
            life_status = 'unknown'

        item['quantity'] = qty
        item['min_stock'] = min_st
        item['lifespan_years'] = life_yrs
        item['age_years'] = age_yrs
        item['remaining_years'] = rem_yrs
        item['life_pct'] = life_pct
        item['life_status'] = life_status

        if item.get('mode') == 'spare':
            if qty == 0:
                item['stock_status'] = 'out'
                low_stock_count += 1
            elif qty <= min_st:
                item['stock_status'] = 'low'
                low_stock_count += 1
            else:
                item['stock_status'] = 'ok'
            spare_assets.append(item)
        else:
            if life_status in ('expired', 'expiring'):
                expiring_count += 1
            in_use_assets.append(item)

    equipment_data = {
        'in_use': in_use_assets,
        'spare': spare_assets,
        'in_use_total_qty': sum(x['quantity'] for x in in_use_assets),
        'spare_total_qty': sum(x['quantity'] for x in spare_assets),
        'expiring_count': expiring_count,
        'low_stock_count': low_stock_count,
    }

    conn.close()
    return render_template(
        'admin_panel.html',
        booking_requests=booking_requests,
        pending_requests=pending_requests,
        schedules=current_schedules,
        schedule_counts=schedule_counts,
        schedule_filter=schedule_filter,
        rooms=rooms,
        selected_room=selected_room,
        week_data=week_data,
        day_headers=day_headers,
        timetable_date_str=timetable_date_str,
        timetable_date_display=timetable_date_display,
        today_date_str=today_date_str,
        prev_week_date_str=prev_week_date_str,
        next_week_date_str=next_week_date_str,
        week_range_label=week_range_label,
        cancellations=cancellations,
        pending_cancellations=pending_cancellations,
        issues=issues,
        pending_issues=pending_issues,
        dashboard_stats=dashboard_stats,
        semester_summary=semester_summary,
        ot_data=ot_data,
        worklog_data=worklog_data,
        deploy_data=deploy_data,
        email_config=email_config,
        teacher_passcode=teacher_passcode,
        verified_users=verified_users,
        blocked_users=blocked_users,
        blocked_emails=blocked_emails,
        admin_permissions=admin_permissions,
        equipment_data=equipment_data
    )


@app.route('/admin/equipment/add', methods=['POST'])
@admin_required
def admin_add_equipment():
    """Thêm mới thiết bị đang dùng tại phòng hoặc nhập kho thiết bị dự phòng."""
    mode = (request.form.get('mode') or 'in_use').strip()
    if mode not in ('in_use', 'spare'):
        mode = 'in_use'
    category = (request.form.get('category') or 'Router').strip()
    name = (request.form.get('name') or '').strip()
    serial_code = (request.form.get('serial_code') or '').strip()
    room = (request.form.get('room') or ('Kho QTTB' if mode == 'spare' else '5.1')).strip()
    try:
        quantity = max(0, int(request.form.get('quantity') or 1))
    except (ValueError, TypeError):
        quantity = 1
    try:
        min_stock = max(0, int(request.form.get('min_stock') or 2))
    except (ValueError, TypeError):
        min_stock = 2
    purchase_date = (request.form.get('purchase_date') or '').strip()
    try:
        lifespan_years = max(0.5, float(request.form.get('lifespan_years') or 5.0))
    except (ValueError, TypeError):
        lifespan_years = 5.0
    status = (request.form.get('status') or 'good').strip()
    if status not in ('good', 'maintenance', 'broken'):
        status = 'good'
    notes = (request.form.get('notes') or '').strip()

    if not name:
        flash("⚠️ Vui lòng nhập Tên / Model thiết bị!", "warning")
        return redirect(url_for('admin_panel', tab='equipment'))

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO equipment_assets (
            mode, category, name, serial_code, room, quantity, min_stock,
            purchase_date, lifespan_years, status, notes, updated_by, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (
        mode, category, name, serial_code, room, quantity, min_stock,
        purchase_date, lifespan_years, status, notes,
        get_current_user_email() or 'Admin', get_vn_now_str('%H:%M %d/%m/%Y')
    ))
    conn.commit()
    conn.close()
    label = "kho thiết bị dự phòng" if mode == 'spare' else f"danh sách thiết bị đang dùng ({room})"
    flash(f"✅ Đã thêm '{name}' (SL: {quantity}) vào {label}!", "success")
    return redirect(url_for('admin_panel', tab='equipment', eq_view=mode))


@app.route('/admin/equipment/<int:asset_id>/adjust-stock', methods=['POST'])
@admin_required
def admin_adjust_equipment_stock(asset_id):
    """Nhập thêm (+) hoặc Xuất kho (-) nhanh số lượng thiết bị dự phòng."""
    action = (request.form.get('action') or 'in').strip().lower()
    try:
        delta = max(1, int(request.form.get('delta') or 1))
    except (ValueError, TypeError):
        delta = 1
    note_extra = (request.form.get('note') or '').strip()

    conn = get_db_connection()
    row = conn.execute("SELECT * FROM equipment_assets WHERE id = ?", (asset_id,)).fetchone()
    if not row:
        conn.close()
        flash("⚠️ Không tìm thấy thiết bị!", "danger")
        return redirect(url_for('admin_panel', tab='equipment', eq_view='spare'))

    cur_qty = int(row['quantity'] or 0)
    if action == 'out':
        new_qty = max(0, cur_qty - delta)
        verb = f"Xuất kho -{delta}"
    else:
        new_qty = cur_qty + delta
        verb = f"Nhập kho +{delta}"

    now_s = get_vn_now_str('%H:%M %d/%m/%Y')
    old_notes = (row['notes'] or '').strip()
    log_entry = f"[{now_s}] {verb}" + (f" ({note_extra})" if note_extra else "")
    new_notes = f"{log_entry} | {old_notes}"[:400] if old_notes else log_entry

    conn.execute('''
        UPDATE equipment_assets
        SET quantity = ?, notes = ?, updated_by = ?, updated_at = ?
        WHERE id = ?
    ''', (new_qty, new_notes, get_current_user_email() or 'Admin', now_s, asset_id))
    conn.commit()
    conn.close()

    min_st = int(row['min_stock'] or 0)
    if new_qty == 0:
        flash(f"🔴 {verb} '{row['name']}': ĐÃ HẾT KHO (Tồn: 0)! Vui lòng lên kế hoạch nhập bổ sung.", "danger")
    elif new_qty <= min_st:
        flash(f"🟠 {verb} '{row['name']}': Tồn kho còn {new_qty} (≤ ngưỡng {min_st} — Sắp hết kho!).", "warning")
    else:
        flash(f"✅ {verb} '{row['name']}' thành công! Tồn kho hiện tại: {new_qty}.", "success")
    return redirect(url_for('admin_panel', tab='equipment', eq_view='spare'))


@app.route('/admin/equipment/<int:asset_id>/update', methods=['POST'])
@admin_required
def admin_update_equipment(asset_id):
    """Cập nhật thông tin / tình trạng / tuổi thọ thiết bị."""
    status = (request.form.get('status') or 'good').strip()
    if status not in ('good', 'maintenance', 'broken'):
        status = 'good'
    room = (request.form.get('room') or '').strip()
    notes = (request.form.get('notes') or '').strip()
    try:
        quantity = max(0, int(request.form.get('quantity') or 1))
    except (ValueError, TypeError):
        quantity = 1
    try:
        min_stock = max(0, int(request.form.get('min_stock') or 2))
    except (ValueError, TypeError):
        min_stock = 2

    conn = get_db_connection()
    row = conn.execute("SELECT mode, name FROM equipment_assets WHERE id = ?", (asset_id,)).fetchone()
    if row:
        conn.execute('''
            UPDATE equipment_assets
            SET room = COALESCE(NULLIF(?, ''), room),
                quantity = ?, min_stock = ?, status = ?, notes = ?,
                updated_by = ?, updated_at = ?
            WHERE id = ?
        ''', (room, quantity, min_stock, status, notes, get_current_user_email() or 'Admin', get_vn_now_str('%H:%M %d/%m/%Y'), asset_id))
        conn.commit()
        eq_view = row['mode']
        flash(f"✅ Đã cập nhật thiết bị '{row['name']}'!", "success")
    else:
        eq_view = 'in_use'
    conn.close()
    return redirect(url_for('admin_panel', tab='equipment', eq_view=eq_view))


@app.route('/admin/equipment/<int:asset_id>/delete', methods=['POST'])
@admin_required
def admin_delete_equipment(asset_id):
    """Xóa thiết bị khỏi danh sách theo dõi."""
    conn = get_db_connection()
    row = conn.execute("SELECT mode, name FROM equipment_assets WHERE id = ?", (asset_id,)).fetchone()
    eq_view = row['mode'] if row else 'in_use'
    conn.execute("DELETE FROM equipment_assets WHERE id = ?", (asset_id,))
    conn.commit()
    conn.close()
    flash(f"🗑️ Đã xóa thiết bị '{row['name'] if row else asset_id}'.", "info")
    return redirect(url_for('admin_panel', tab='equipment', eq_view=eq_view))

@app.route('/api/network-heartbeat', methods=['POST'])
def api_network_heartbeat():
    """[#QTTB-03 Hybrid Push] API nhận dữ liệu quét 8 Router (full telemetry hoặc ping-only) từ B42Lab NetAgent tại trường."""
    import hmac as _hmac
    data = request.get_json(silent=True) or {}
    provided_key = (data.get('agent_key') or request.headers.get('X-Agent-Key') or '').strip()

    conn = get_db_connection()
    ak_row = conn.execute("SELECT value FROM system_settings WHERE key = 'netagent_key'").fetchone()
    expected_key = ak_row['value'] if ak_row and ak_row['value'] else 'b42lab-secret-2026'

    if not provided_key or not _hmac.compare_digest(provided_key, expected_key):
        conn.close()
        return jsonify({'success': False, 'message': 'Invalid agent_key'}), 403

    now_str = get_vn_now_str('%H:%M:%S %d/%m/%Y')
    results = data.get('rooms', {})
    if not results and data.get('room'):
        results = {str(data['room']): {'status': data.get('status', 'online'), 'ping_ms': data.get('ping_ms')}}

    persisted_count = 0
    for r_code, r_info in results.items():
        if r_code not in ROOMS_LIST or not isinstance(r_info, dict):
            continue
        if 'telemetry' in r_info or 'room_state' in r_info:
            poll_res = dict(r_info)
            poll_res['room'] = r_code
            poll_res['updated_at'] = r_info.get('updated_at') or now_str
            _persist_router_poll_result(conn, poll_res)
            persisted_count += 1
        else:
            st = 'online' if r_info.get('status') in ('online', 1, True, '1') else 'offline'
            p_ms = r_info.get('ping_ms')
            conn.execute('''
                UPDATE room_network_status
                SET status = ?, ping_ms = ?, updated_at = ?
                WHERE room = ?
            ''', (st, p_ms, now_str, r_code))
            persisted_count += 1

    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('last_netagent_push_at', ?)", (now_str,))
    conn.commit()

    rows = conn.execute("SELECT room, target_ip, https_port, router_model FROM room_network_status ORDER BY room").fetchall()
    targets = {row['room']: row['target_ip'] for row in rows}
    room_configs_out = [dict(row) for row in rows]
    oui_row = conn.execute("SELECT value FROM system_settings WHERE key = 'pc_mac_ouis'").fetchone()
    pc_mac_ouis = (oui_row['value'] if oui_row and oui_row['value'] else '4C:D7:17,00:68:EB,80:E8:2C')
    conn.close()

    return jsonify({
        'success': True,
        'updated_at': now_str,
        'persisted_count': persisted_count,
        'targets': targets,
        'room_configs': room_configs_out,
        'pc_mac_ouis': pc_mac_ouis
    })

@app.route('/api/network-status')
@admin_required
def api_network_status():
    """[#QTTB-03] API trả về trạng thái mạng & thông số 8 Router Grandstream (GCC6010 & GWN7062G) theo thời gian thực."""
    conn = get_db_connection()
    rows = conn.execute("SELECT * FROM room_network_status").fetchall()
    cfg_rows = conn.execute(
        "SELECT key, value FROM system_settings WHERE key IN ('router_admin_user', 'router_admin_pass', 'router_default_port')"
    ).fetchall()

    cfg_map = {r['key']: (r['value'] or '') for r in cfg_rows}
    room_map = {}
    online_count = 0
    offline_rooms = []
    last_update = ''

    for row in rows:
        d = dict(row)
        r = d['room']
        st = d.get('status') or 'online'
        if st == 'online':
            online_count += 1
        else:
            offline_rooms.append(f"P.{r}")
        if d.get('updated_at'):
            last_update = d['updated_at']

        try:
            telem = json.loads(d.get('telemetry_json') or '{}')
            if not isinstance(telem, dict):
                telem = {}
        except Exception:
            telem = {}

        rx_bps = int(d.get('rx_rate_bps') or 0)
        tx_bps = int(d.get('tx_rate_bps') or 0)
        tot_rx = int(d.get('total_rx_bytes') or 0)
        tot_tx = int(d.get('total_tx_bytes') or 0)

        room_map[r] = {
            'room': r,
            'target_ip': d.get('target_ip') or '8.8.8.8',
            'https_port': int(d.get('https_port') or 443),
            'router_model': d.get('router_model') or DEFAULT_ROOM_MODELS.get(r, 'GWN7062G'),
            'lan_ip': d.get('lan_ip') or DEFAULT_LAN_SUBNETS.get(r, '192.168.1.1'),
            'status': st,
            'room_state': d.get('room_state') or ('wan_ping_only' if st == 'online' else 'offline'),
            'room_state_label': d.get('room_state_label') or (f"Ping WAN Online ({d.get('ping_ms') or 12}ms)" if st == 'online' else 'Mất kết nối WAN'),
            'ping_ms': d.get('ping_ms'),
            'online_clients': int(d.get('online_clients') or 0),
            'arp_count': int(d.get('arp_count') or 0),
            'rx_rate_bps': rx_bps,
            'tx_rate_bps': tx_bps,
            'rx_rate_str': format_rate_human(rx_bps),
            'tx_rate_str': format_rate_human(tx_bps),
            'total_rx_str': format_bytes_human(tot_rx),
            'total_tx_str': format_bytes_human(tot_tx),
            'cpu_usage': int(d.get('cpu_usage') or 0),
            'mem_usage': int(d.get('mem_usage') or 0),
            'temp_c': int(d.get('temp_c') or 0),
            'updated_at': d.get('updated_at') or '',
            'live_session': get_live_room_session_summary(conn, r),
            'telemetry': telem
        }
    conn.close()

    return jsonify({
        'success': True,
        'online_count': online_count,
        'total_rooms': len(rows),
        'offline_rooms': offline_rooms,
        'last_update': last_update,
        'router_config': {
            'admin_user': cfg_map.get('router_admin_user') or 'admin',
            'default_port': int(cfg_map.get('router_default_port') or 443)
        },
        'room_map': room_map
    })


def _persist_router_poll_result(conn, poll_res):
    """Lưu kết quả quét 1 Router Grandstream vào bảng room_network_status."""
    r = poll_res['room']
    telem_str = json.dumps(poll_res.get('telemetry') or {}, ensure_ascii=False)
    conn.execute('''
        UPDATE room_network_status
        SET status = ?,
            ping_ms = ?,
            updated_at = ?,
            router_model = ?,
            https_port = ?,
            lan_ip = ?,
            room_state = ?,
            room_state_label = ?,
            online_clients = ?,
            arp_count = ?,
            rx_rate_bps = ?,
            tx_rate_bps = ?,
            total_rx_bytes = ?,
            total_tx_bytes = ?,
            cpu_usage = ?,
            mem_usage = ?,
            temp_c = ?,
            telemetry_json = ?
        WHERE room = ?
    ''', (
        poll_res.get('status', 'online'),
        poll_res.get('ping_ms', 0),
        poll_res.get('updated_at', get_vn_now_str('%H:%M:%S %d/%m/%Y')),
        poll_res.get('router_model') or DEFAULT_ROOM_MODELS.get(r, 'AIRPRO'),
        int(poll_res.get('https_port') or 443),
        poll_res.get('lan_ip') or DEFAULT_LAN_SUBNETS.get(r, '192.168.1.1'),
        poll_res.get('room_state', 'wan_ping_only'),
        poll_res.get('room_state_label', ''),
        int(poll_res.get('online_clients') or 0),
        int(poll_res.get('arp_count') or 0),
        int(poll_res.get('rx_rate_bps') or 0),
        int(poll_res.get('tx_rate_bps') or 0),
        int(poll_res.get('total_rx_bytes') or 0),
        int(poll_res.get('total_tx_bytes') or 0),
        int(poll_res.get('cpu_usage') or 0),
        int(poll_res.get('mem_usage') or 0),
        int(poll_res.get('temp_c') or 0),
        telem_str,
        r
    ))
    record_room_ca_session_sample(conn, poll_res)


@app.route('/admin/network-config', methods=['POST'])
@admin_required
def save_network_config():
    """[#QTTB-03] Lưu cấu hình IP WAN, Port, Model (GCC6010 / AirPro / GWN7062G) và 2 tài khoản Admin của 8 Router."""
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    admin_user = (request.form.get('router_admin_user') or '').strip()
    admin_pass = (request.form.get('router_admin_pass') or '').strip()
    default_port = (request.form.get('router_default_port') or '').strip()

    airpro_user = (request.form.get('airpro_admin_user') or '').strip()
    airpro_pass = (request.form.get('airpro_admin_pass') or '').strip()
    airpro_port = (request.form.get('airpro_default_port') or '').strip()

    conn = get_db_connection()
    if admin_user:
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('router_admin_user', ?)", (admin_user,))
    if admin_pass:
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('router_admin_pass', ?)", (encrypt_router_secret(admin_pass),))
    if default_port and default_port.isdigit():
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('router_default_port', ?)", (default_port,))

    if airpro_user:
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('airpro_admin_user', ?)", (airpro_user,))
    if airpro_pass:
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('airpro_admin_pass', ?)", (encrypt_router_secret(airpro_pass),))
    if airpro_port and airpro_port.isdigit():
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('airpro_default_port', ?)", (airpro_port,))

    for r in ROOMS_LIST:
        ip_val = (request.form.get(f"ip_{r}") or '8.8.8.8').strip()
        model_val = (request.form.get(f"model_{r}") or DEFAULT_ROOM_MODELS.get(r, 'AIRPRO')).strip()
        fallback_port = airpro_port if model_val.upper() == 'AIRPRO' else (default_port or '443')
        port_raw = (request.form.get(f"port_{r}") or fallback_port or '80').strip()
        port_val = int(port_raw) if port_raw.isdigit() else (80 if model_val.upper() == 'AIRPRO' else 443)
        conn.execute(
            "UPDATE room_network_status SET target_ip = ?, https_port = ?, router_model = ? WHERE room = ?",
            (ip_val, port_val, model_val, r)
        )
    conn.commit()
    conn.close()

    if request.is_json or request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return jsonify({'success': True, 'message': 'Đã lưu cấu hình IP WAN, Port, Model & Tài khoản cho 8 Router!'})

    flash("✅ Đã lưu cấu hình IP WAN, Port, Model (GCC6010 / AirPro) & 2 Tài khoản Admin cho 8 Router!", "success")
    return redirect(url_for('admin_panel', tab=return_tab))


_SCAN_COOLDOWN_SEC = 5.0
_LAST_FULL_SCAN_TS = 0.0
_SCAN_COOLDOWN_LOCK = threading.Lock()


def is_cloud_hosted_env():
    """Nhận diện server đang chạy trên PythonAnywhere / Cloud (ngoài mạng LAN trường 10.29.37.x)."""
    return bool(
        os.environ.get('PYTHONANYWHERE_DOMAIN')
        or os.environ.get('PYTHONANYWHERE_SITE')
        or os.environ.get('CLOUD_HYBRID_MODE', '').strip().lower() in ('1', 'true', 'yes')
    )


@app.route('/admin/network-ping-now', methods=['POST'])
@app.route('/api/router-monitor/scan-now', methods=['POST'])
@admin_required
def admin_network_ping_now():
    """[#QTTB-03] Quét Realtime đồng thời cả 8 Router (GCC6010 & AirPro), có cooldown 5s chống spam.
    Trên PythonAnywhere / Cloud: không tự quét IP LAN nội bộ (tránh ghi đè Offline), chỉ trả về dữ liệu mới nhất từ NetAgent."""
    global _LAST_FULL_SCAN_TS
    req_data = request.get_json(silent=True) or {}
    single_room = (req_data.get('room') or '').strip()

    if is_cloud_hosted_env():
        conn = get_db_connection()
        row = conn.execute("SELECT value FROM system_settings WHERE key = 'last_netagent_push_at'").fetchone()
        conn.close()
        last_push = (row['value'] if row and row['value'] else '').strip()
        msg = (
            f"Đang chạy chế độ Cloud (PythonAnywhere) — Đã nạp dữ liệu mới nhất từ NetAgent tại trường (đồng bộ lúc {last_push})."
            if last_push else
            "Đang chạy chế độ Cloud (PythonAnywhere) — Chưa nhận dữ liệu từ NetAgent. Hãy chạy b42_network_agent.py trên máy nội bộ tại trường để đẩy trạng thái 8 Router."
        )
        return jsonify({
            'success': True,
            'cloud_mode': True,
            'updated_at': last_push or get_vn_now_str('%H:%M:%S %d/%m/%Y'),
            'scanned_rooms': [single_room] if (single_room and single_room in ROOMS_LIST) else list(ROOMS_LIST),
            'message': msg
        })

    if not single_room:
        with _SCAN_COOLDOWN_LOCK:
            now_mono = time.monotonic()
            if (now_mono - _LAST_FULL_SCAN_TS) < _SCAN_COOLDOWN_SEC:
                return jsonify({
                    'success': True,
                    'cached': True,
                    'updated_at': get_vn_now_str('%H:%M:%S %d/%m/%Y'),
                    'scanned_rooms': list(ROOMS_LIST)
                })
            _LAST_FULL_SCAN_TS = now_mono

    conn = get_db_connection()
    cfg_rows = conn.execute(
        "SELECT key, value FROM system_settings WHERE key IN ('router_admin_user', 'router_admin_pass', 'airpro_admin_user', 'airpro_admin_pass', 'pc_mac_ouis')"
    ).fetchall()
    cfg_map = {r['key']: (r['value'] or '') for r in cfg_rows}
    r_user = cfg_map.get('router_admin_user') or 'admin'
    r_pass = decrypt_router_secret(cfg_map.get('router_admin_pass') or '')
    a_user = cfg_map.get('airpro_admin_user') or 'admin'
    a_pass = decrypt_router_secret(cfg_map.get('airpro_admin_pass') or '')
    pc_mac_ouis = cfg_map.get('pc_mac_ouis') or '4C:D7:17,00:68:EB,80:E8:2C'

    if single_room and single_room in ROOMS_LIST:
        rows = conn.execute("SELECT * FROM room_network_status WHERE room = ?", (single_room,)).fetchall()
    else:
        rows = conn.execute("SELECT * FROM room_network_status").fetchall()

    room_configs = [dict(r) for r in rows]
    poll_results = poll_all_routers_concurrently(
        room_configs,
        username=r_user,
        password=r_pass,
        airpro_user=a_user,
        airpro_pass=a_pass,
        pc_mac_ouis=pc_mac_ouis
    )

    now_str = get_vn_now_str('%H:%M:%S %d/%m/%Y')
    for r_code, res in poll_results.items():
        _persist_router_poll_result(conn, res)
    conn.commit()
    conn.close()

    return jsonify({
        'success': True,
        'updated_at': now_str,
        'scanned_rooms': list(poll_results.keys())
    })


@app.route('/api/router-monitor/reboot/<room>', methods=['POST'])
@admin_required
def api_router_monitor_reboot(room):
    """[#QTTB-03] Khởi động lại (Reboot) Router Grandstream của phòng chỉ định từ xa."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền khởi động lại Router.'}), 403
    if room not in ROOMS_LIST:
        return jsonify({'success': False, 'message': 'Mã phòng không hợp lệ.'}), 400

    conn = get_db_connection()
    row = conn.execute("SELECT * FROM room_network_status WHERE room = ?", (room,)).fetchone()
    cfg_rows = conn.execute(
        "SELECT key, value FROM system_settings WHERE key IN ('router_admin_user', 'router_admin_pass')"
    ).fetchall()
    conn.close()

    if not row:
        return jsonify({'success': False, 'message': 'Không tìm thấy cấu hình Router của phòng này.'}), 404

    cfg_map = {r['key']: (r['value'] or '') for r in cfg_rows}
    r_user = cfg_map.get('router_admin_user') or 'admin'
    r_pass = decrypt_router_secret(cfg_map.get('router_admin_pass') or '')
    d = dict(row)

    ok, msg = reboot_grandstream_router(
        d.get('target_ip') or '8.8.8.8',
        https_port=int(d.get('https_port') or 443),
        username=r_user,
        password=r_pass,
        model_hint=d.get('router_model') or 'auto'
    )
    return jsonify({'success': ok, 'message': msg}), (200 if ok else 400)


@app.route('/api/router-monitor/pc-ouis', methods=['POST'])
@admin_required
def api_router_monitor_save_pc_ouis():
    """Lưu danh sách tiền tố MAC OUI chuẩn của PC phòng máy."""
    from grandstream_router_monitor import parse_pc_mac_ouis
    data = request.get_json(silent=True) or {}
    raw_ouis = (data.get('pc_mac_ouis') or '').strip()
    norm_set = sorted(parse_pc_mac_ouis(raw_ouis))
    norm_str = ','.join(norm_set)
    conn = get_db_connection()
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('pc_mac_ouis', ?)", (norm_str,))
    conn.commit()
    conn.close()
    return jsonify({'success': True, 'pc_mac_ouis': norm_str})


@app.route('/admin/ca-time-config', methods=['POST'])
@admin_required
def save_ca_time_config():
    """Lưu cấu hình giờ Bắt đầu / Kết thúc của 4 Ca học."""
    return_tab = (request.form.get('return_tab') or 'overview').strip()
    conn = get_db_connection()
    for slot in range(1, 5):
        s_val = (request.form.get(f'ca{slot}_start') or '').strip()
        e_val = (request.form.get(f'ca{slot}_end') or '').strip()
        if s_val and ':' in s_val:
            conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES (?, ?)", (f'ca{slot}_start', s_val))
        if e_val and ':' in e_val:
            conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES (?, ?)", (f'ca{slot}_end', e_val))
    conn.commit()
    conn.close()
    flash("✅ Đã cập nhật khung giờ 4 Ca học thành công!", "success")
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/export-usage-report')
@admin_required
def export_usage_report():
    """Xuất báo cáo Excel hiệu suất sử dụng PC 8 phòng theo Tuần / Tháng / Học kỳ."""
    import importlib
    import usage_report_generator as _urg
    importlib.reload(_urg)
    mode = (request.args.get('mode') or 'week').strip().lower()
    if mode not in ('week', 'month', 'semester'):
        mode = 'week'
    conn = get_db_connection()
    buf, _ = _urg.build_usage_excel_report(conn, mode=mode)
    conn.close()
    filename = f"Bao_Cao_Su_Dung_PC_{mode}_{get_vn_today_iso()}.xlsx"
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename
    )

@app.route('/admin/download-netagent')
@admin_required
def download_netagent_script():
    """Tải trực tiếp file script b42_network_agent.py đã điền sẵn 8 IP Router, URL và khóa bảo mật (trên RAM để không kích hoạt Flask reload)."""
    conn = get_db_connection()
    rows = conn.execute("SELECT room, target_ip FROM room_network_status").fetchall()
    conn.close()
    ip_dict = {row['room']: row['target_ip'] for row in rows}

    app_dir = os.path.dirname(os.path.abspath(__file__))
    agent_path = os.path.join(app_dir, 'b42_network_agent.py')
    if os.path.exists(agent_path):
        with open(agent_path, 'r', encoding='utf-8') as f:
            content = f.read()
        lines = ["ROOM_TARGETS = {"]
        for r in ROOMS_LIST:
            lines.append(f'    "{r}": "{ip_dict.get(r, "8.8.8.8")}",')
        lines.append("}")
        new_block = "\n".join(lines)
        content = re.sub(r'ROOM_TARGETS\s*=\s*\{[^}]*\}', new_block, content)
        current_server_url = request.host_url.rstrip('/')
        content = content.replace('DEFAULT_SERVER_URL = "http://127.0.0.1:5000"', f'DEFAULT_SERVER_URL = "{current_server_url}"')
        return Response(
            content,
            mimetype='application/octet-stream',
            headers={'Content-Disposition': 'attachment; filename="b42_network_agent.py"'}
        )
    return "File b42_network_agent.py not found", 404


@app.route('/admin/export-semester-report')
@admin_required
def export_semester_report():
    """Xuất file Excel (.xlsx) Báo cáo Tần suất Khai thác Phòng máy tính Học kỳ (4 Sheet chuẩn QTTB)."""
    semester_mode = request.args.get('semester', 'hk1').strip().lower()
    academic_year = request.args.get('academic_year', '').strip()
    from_date = request.args.get('from_date', '').strip()
    to_date = request.args.get('to_date', '').strip()

    conn = get_db_connection()
    schedules_rows = conn.execute("SELECT * FROM schedules ORDER BY room ASC, day_of_week ASC, start_period ASC").fetchall()
    issues_rows = conn.execute("SELECT * FROM issue_reports ORDER BY created_at DESC").fetchall()
    bookings_rows = conn.execute("SELECT * FROM booking_requests ORDER BY id DESC").fetchall()
    try:
        net_rows = conn.execute("SELECT * FROM room_network_status").fetchall()
    except Exception:
        net_rows = []
    conn.close()

    filter_res = filter_schedules_for_report(
        all_schedules=schedules_rows,
        semester_mode=semester_mode,
        academic_year=academic_year,
        from_date_str=from_date,
        to_date_str=to_date
    )

    if len(filter_res['rows']) == 0:
        flash(
            f"⚠️ Không tìm thấy dữ liệu môn học nào thuộc {filter_res['semester_short']} ({filter_res['academic_year']}) "
            f"trong Thời khóa biểu hiện tại! Vui lòng kiểm tra lại thời gian Bắt đầu – Kết thúc (Giai đoạn) của các môn học "
            f"hoặc Import lịch học cho kỳ này trước khi xuất báo cáo.",
            "warning"
        )
        return redirect(url_for('admin_panel', tab='schedules'))

    excel_buffer, filename = build_semester_report_excel(
        all_schedules=schedules_rows,
        issues_list=issues_rows,
        bookings_list=bookings_rows,
        net_status_list=net_rows,
        semester_mode=semester_mode,
        academic_year=academic_year,
        from_date_str=from_date,
        to_date_str=to_date
    )

    return send_file(
        excel_buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


def _parse_monthly_report_params():
    """Trích xuất và kiểm tra tham số tháng/năm hợp lệ cho báo cáo tháng."""
    today = get_vn_today()
    month = request.args.get('month', today.month, type=int) or today.month
    year = request.args.get('year', today.year, type=int) or today.year
    if month < 1 or month > 12:
        month = today.month
    if year < 2000 or year > 2100:
        year = today.year
    return month, year


@app.route('/admin/export-monthly-report-excel')
@admin_required
def export_monthly_report_excel():
    """Xuất file Excel (.xlsx) Báo cáo Tích hợp Vận hành & Khai thác 8 Phòng máy theo Tháng (4 Sheet chi tiết)."""
    month, year = _parse_monthly_report_params()
    excel_buffer = build_monthly_excel_report(month, year)
    filename = f"BaoCao_KhaiThac_PhongMay_Thang_{month:02d}_{year}.xlsx"
    return send_file(
        excel_buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/admin/export-monthly-report-word')
@admin_required
def export_monthly_report_word():
    """Xuất file Word (.docx) Báo cáo Tóm tắt chuẩn thể thức văn bản hành chính theo Tháng (Header chuẩn CSLT)."""
    month, year = _parse_monthly_report_params()
    word_buffer = build_monthly_word_report(month, year)
    filename = f"BaoCao_TomTat_PhongMay_Thang_{month:02d}_{year}.docx"
    return send_file(
        word_buffer,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )


def build_overtime_report_excel(ot_rows, month_str):
    """Xuất file Excel bảng chấm công và theo dõi tăng ca (OT)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Bang Cham Cong OT"
    ws.views.sheetView[0].showGridLines = True

    font_title = Font(name="Calibri", size=14, bold=True, color="0F2942")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="475569")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill("solid", fgColor="0F2942")
    fill_summary = PatternFill("solid", fgColor="F0FDFA")
    font_summary = Font(name="Calibri", size=11, bold=True, color="0D9488")
    font_body = Font(name="Calibri", size=10, color="1F2937")
    font_bold = Font(name="Calibri", size=10, bold=True, color="1F2937")
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )

    ws.merge_cells("A1:G1")
    ws["A1"] = "BẢNG TỔNG HỢP THEO DÕI VÀ CHẤM CÔNG TĂNG CA (OT)"
    ws["A1"].font = font_title
    ws["A1"].alignment = align_center

    ws.merge_cells("A2:G2")
    display_period = f"Tháng {month_str}" if month_str != 'all' else "Toàn bộ thời gian"
    ws["A2"] = f"Hệ thống Phòng máy tính Tòa B4.2 (Cơ sở 2) • Ký theo dõi: {display_period}"
    ws["A2"].font = font_subtitle
    ws["A2"].alignment = align_center

    headers = ["STT", "Ngày OT", "Nhân sự", "Bộ phận / Vị trí", "Khung giờ & Số giờ", "Nội dung / Nhiệm vụ tăng ca", "Trạng thái"]
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = thin_border
    ws.row_dimensions[4].height = 26

    total_hours = 0.0
    for idx, r in enumerate(ot_rows, 1):
        row_num = 4 + idx
        h_val = float(r['hours'] or 0)
        total_hours += h_val
        st_text = "Đã hoàn thành (Đã làm)" if r['status'] == 'Completed' else "Chưa tới hạn"
        time_display = f"{r['start_time']} - {r['end_time']} ({h_val:g}h)" if (r['start_time'] and r['end_time']) else f"{h_val:g} giờ"

        cells_data = [
            (idx, align_center, font_body),
            (r['ot_date'], align_center, font_bold),
            (r['staff_name'], align_left, font_bold),
            (r['role'], align_left, font_body),
            (time_display, align_center, font_body),
            (r['purpose'] or "", align_left, font_body),
            (st_text, align_center, font_body)
        ]
        for c_idx, (val, al, fn) in enumerate(cells_data, 1):
            c = ws.cell(row=row_num, column=c_idx, value=val)
            c.alignment = al
            c.font = fn
            c.border = thin_border
        ws.row_dimensions[row_num].height = 20

    sum_row = 5 + len(ot_rows)
    ws.merge_cells(f"A{sum_row}:D{sum_row}")
    ws[f"A{sum_row}"] = "TỔNG CỘNG SỐ GIỜ TĂNG CA:"
    ws[f"A{sum_row}"].font = font_summary
    ws[f"A{sum_row}"].alignment = align_right
    ws[f"A{sum_row}"].fill = fill_summary

    sum_cell = ws.cell(row=sum_row, column=5, value=f"{total_hours:g} giờ")
    sum_cell.font = font_summary
    sum_cell.alignment = align_center
    sum_cell.fill = fill_summary

    ws.merge_cells(f"F{sum_row}:G{sum_row}")
    ws[f"F{sum_row}"].fill = fill_summary

    for c in range(1, 8):
        ws.cell(row=sum_row, column=c).border = thin_border

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['F'].width = 36

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"Bang_Cham_Cong_OT_{month_str}.xlsx"
    return output, filename


@app.route('/admin/overtime/add', methods=['POST'])
@admin_required
def add_overtime():
    """Thêm một ca tăng ca (OT) mới."""
    ot_date = request.form.get('ot_date', '').strip()
    staff_name = request.form.get('staff_name', '').strip()
    role = request.form.get('role', 'Nhân viên Trực phòng').strip()
    start_time = request.form.get('start_time', '').strip()
    end_time = request.form.get('end_time', '').strip()
    raw_hours = request.form.get('hours', '').strip()
    purpose = request.form.get('purpose', '').strip()
    status = request.form.get('status', 'Pending').strip()
    notes = request.form.get('notes', '').strip()

    hours = 0.0
    if raw_hours:
        try:
            hours = float(raw_hours)
        except ValueError:
            hours = 0.0
    elif start_time and end_time:
        try:
            t1 = datetime.datetime.strptime(start_time, '%H:%M')
            t2 = datetime.datetime.strptime(end_time, '%H:%M')
            diff = (t2 - t1).total_seconds() / 3600.0
            if diff < 0:
                diff += 24.0
            hours = round(diff, 2)
        except Exception:
            hours = 0.0

    if not ot_date or not staff_name or hours <= 0:
        flash("⚠️ Vui lòng nhập đầy đủ Ngày, Tên nhân sự và Số giờ tăng ca hợp lệ!", "warning")
        return redirect(url_for('admin_panel', tab='overtime'))

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO overtime_records (ot_date, staff_name, role, start_time, end_time, hours, purpose, status, notes)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (ot_date, staff_name, role, start_time, end_time, hours, purpose, status, notes))
    conn.commit()
    conn.close()

    target_month = ot_date[:7] if len(ot_date) >= 7 else 'all'
    flash(f"✅ Đã ghi nhận lịch tăng ca cho {staff_name} ({hours:g} giờ - {ot_date}) thành công!", "success")
    return redirect(url_for('admin_panel', tab='overtime', ot_month=target_month))


@app.route('/admin/overtime/toggle-status/<int:ot_id>', methods=['POST'])
@admin_required
def toggle_overtime_status(ot_id):
    """Cập nhật trạng thái Đã làm <-> Chưa tới hạn cho ca tăng ca từ Dropdown."""
    current_month = request.args.get('ot_month', '').strip()
    conn = get_db_connection()
    row = conn.execute("SELECT status, staff_name, ot_date FROM overtime_records WHERE id = ?", (ot_id,)).fetchone()
    if row:
        requested_status = (request.form.get('status') or '').strip()
        if requested_status in ('Pending', 'Completed'):
            new_status = requested_status
        else:
            new_status = 'Completed' if row['status'] != 'Completed' else 'Pending'
        conn.execute("UPDATE overtime_records SET status = ? WHERE id = ?", (new_status, ot_id))
        conn.commit()
        st_text = "Đã làm" if new_status == 'Completed' else "Chưa tới hạn"
        flash(f"✅ Đã cập nhật trạng thái ca tăng ca của {row['staff_name']} sang '{st_text}'!", "success")
    conn.close()
    return redirect(url_for('admin_panel', tab='overtime', ot_month=current_month if current_month else None))


@app.route('/admin/overtime/delete/<int:ot_id>', methods=['POST'])
@admin_required
def delete_overtime(ot_id):
    """Xóa một bản ghi tăng ca."""
    current_month = request.args.get('ot_month', '').strip()
    conn = get_db_connection()
    conn.execute("DELETE FROM overtime_records WHERE id = ?", (ot_id,))
    conn.commit()
    conn.close()
    flash("🗑️ Đã xóa bản ghi tăng ca thành công!", "success")
    return redirect(url_for('admin_panel', tab='overtime', ot_month=current_month if current_month else None))


@app.route('/admin/overtime/export', methods=['GET'])
@admin_required
def export_overtime_excel():
    """Xuất file Excel bảng chấm công OT theo tháng."""
    month = request.args.get('month', get_vn_today().strftime('%Y-%m')).strip()
    conn = get_db_connection()
    if month == 'all':
        rows = conn.execute("SELECT * FROM overtime_records ORDER BY ot_date ASC, id ASC").fetchall()
    else:
        rows = conn.execute("SELECT * FROM overtime_records WHERE ot_date LIKE ? ORDER BY ot_date ASC, id ASC", (f"{month}%",)).fetchall()
    conn.close()

    excel_buffer, filename = build_overtime_report_excel(rows, month)
    return send_file(
        excel_buffer,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================================
# QUẢN LÝ NHẬT KÝ CÔNG VIỆC (WORK LOG) & CHECKLIST DEPLOY 8 PHÒNG MÁY
# ==========================================

WORKLOG_CATEGORY_LABELS = {
    'server_net': 'Server / Router / Switch',
    'vmware': 'VMware / OS / Image',
    'support': 'Hỗ trợ GV (PM / Phần cứng)',
    'booking': 'Xử lý Mượn phòng máy',
    'process': 'Cải tiến Quy trình QTTB',
    'office': 'Công việc Văn phòng khác'
}

WORKLOG_STATUS_LABELS = {
    'completed': 'Hoàn thành',
    'in_progress': 'Đang xử lý'
}

WORKLOG_PRIORITY_LABELS = {
    'urgent': 'Khẩn cấp',
    'high': 'Ưu tiên cao',
    'normal': 'Bình thường'
}

def calculate_worklog_duration(work_date_str, completed_date_str, status):
    """
    Tính số ngày xử lý công việc giữa work_date và completed_date.
    Trả về dict gồm:
      - days: số ngày (int) hoặc None
      - label: text hiển thị ('Trong ngày', '1 ngày', '3 ngày', 'Đang xử lý (2 ngày)', v.v.)
      - badge_class: class màu badge
    """
    if not work_date_str:
        return {'days': None, 'label': '—', 'badge_class': 'text-muted'}

    try:
        start_d = datetime.datetime.strptime(work_date_str[:10], '%Y-%m-%d').date()
    except Exception:
        return {'days': None, 'label': '—', 'badge_class': 'text-muted'}

    if status == 'completed':
        if completed_date_str:
            try:
                end_d = datetime.datetime.strptime(completed_date_str[:10], '%Y-%m-%d').date()
            except Exception:
                end_d = start_d
        else:
            # Nếu chưa lưu completed_date (dữ liệu cũ), mặc định lấy work_date để là xong trong ngày
            end_d = start_d

        diff = (end_d - start_d).days
        if diff <= 0:
            return {'days': 0, 'label': 'Trong ngày', 'badge_class': 'bg-success bg-opacity-10 text-success border border-success'}
        elif diff == 1:
            return {'days': 1, 'label': '1 ngày', 'badge_class': 'bg-primary bg-opacity-10 text-primary border border-primary'}
        else:
            return {'days': diff, 'label': f"{diff} ngày", 'badge_class': 'bg-info bg-opacity-15 text-dark border border-info'}
    else:
        # Đang làm (in_progress hoặc pending)
        today = get_vn_today()
        elapsed = (today - start_d).days
        if elapsed <= 0:
            return {'days': 0, 'label': 'Hôm nay', 'badge_class': 'bg-light text-secondary border'}
        elif elapsed == 1:
            return {'days': 1, 'label': '1 ngày qua', 'badge_class': 'bg-warning bg-opacity-15 text-dark border border-warning'}
        else:
            return {'days': elapsed, 'label': f"{elapsed} ngày qua", 'badge_class': 'bg-warning bg-opacity-25 text-danger border border-warning'}


@app.route('/admin/worklog/add', methods=['POST'])
@admin_required
def add_worklog():
    """Thêm công việc mới vào Nhật ký công việc thường nhật."""
    work_date = (request.form.get('work_date') or get_vn_today_iso()).strip()
    shift_name = (request.form.get('shift_name') or 'Ca sáng').strip()
    category = (request.form.get('category') or 'server_net').strip()
    target_rooms = (request.form.get('target_rooms') or 'Tất cả 8 phòng').strip()
    content = (request.form.get('content') or '').strip()
    notes = (request.form.get('notes') or '').strip()
    priority = (request.form.get('priority') or 'normal').strip()
    status = (request.form.get('status') or 'in_progress').strip()
    created_by = get_current_user_email() or 'Admin'
    today_iso = get_vn_today_iso()
    completed_date = today_iso if status == 'completed' else None

    if not content:
        flash("⚠️ Vui lòng nhập nội dung công việc!", "warning")
        return redirect(url_for('admin_panel', tab='worklog'))

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO work_logs (work_date, shift_name, category, target_rooms, content, notes, priority, status, created_by, completed_date, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (work_date, shift_name, category, target_rooms, content, notes, priority, status, created_by, completed_date, get_vn_now_iso()))
    conn.commit()
    conn.close()

    flash("✅ Đã thêm công việc mới vào Nhật ký công việc!", "success")
    return redirect(url_for('admin_panel', tab='worklog'))


@app.route('/admin/worklog/edit/<int:log_id>', methods=['POST'])
@admin_required
def edit_worklog(log_id):
    """Chỉnh sửa nội dung và ghi chú của một công việc trong Nhật ký."""
    work_date = (request.form.get('work_date') or get_vn_today_iso()).strip()
    shift_name = (request.form.get('shift_name') or 'Ca sáng').strip()
    category = (request.form.get('category') or 'server_net').strip()
    target_rooms = (request.form.get('target_rooms') or 'Tất cả 8 phòng').strip()
    content = (request.form.get('content') or '').strip()
    notes = (request.form.get('notes') or '').strip()
    priority = (request.form.get('priority') or 'normal').strip()
    status = (request.form.get('status') or 'in_progress').strip()

    if not content:
        flash("⚠️ Nội dung công việc không được để trống!", "warning")
        return redirect(url_for('admin_panel', tab='worklog'))

    today_iso = get_vn_today_iso()
    conn = get_db_connection()
    row = conn.execute("SELECT status, completed_date FROM work_logs WHERE id = ?", (log_id,)).fetchone()
    if status == 'completed':
        completed_date = (row['completed_date'] if row and row['completed_date'] else today_iso)
    else:
        completed_date = None

    conn.execute('''
        UPDATE work_logs
        SET work_date = ?, shift_name = ?, category = ?, target_rooms = ?,
            content = ?, notes = ?, priority = ?, status = ?, completed_date = ?
        WHERE id = ?
    ''', (work_date, shift_name, category, target_rooms, content, notes, priority, status, completed_date, log_id))
    conn.commit()
    conn.close()

    flash(f"✏️ Đã cập nhật công việc #{log_id} thành công!", "success")
    return redirect(url_for('admin_panel', tab='worklog'))


@app.route('/admin/worklog/toggle-status/<int:log_id>', methods=['POST'])
@admin_required
def toggle_worklog_status(log_id):
    """Cập nhật trạng thái công việc từ Dropdown (Đang xử lý <-> Hoàn thành)."""
    conn = get_db_connection()
    row = conn.execute("SELECT status, work_date, completed_date FROM work_logs WHERE id = ?", (log_id,)).fetchone()
    if row:
        cur = row['status'] or 'in_progress'
        requested_status = (request.form.get('status') or '').strip()
        today_iso = get_vn_today_iso()

        if requested_status in ('in_progress', 'completed'):
            nxt = requested_status
        else:
            nxt = 'completed' if cur != 'completed' else 'in_progress'

        if nxt == 'completed':
            completed_date = today_iso
        else:
            completed_date = None

        conn.execute("UPDATE work_logs SET status = ?, completed_date = ? WHERE id = ?", (nxt, completed_date, log_id))
        conn.commit()

        if nxt == 'completed':
            dur = calculate_worklog_duration(row['work_date'], completed_date, 'completed')
            flash(f"✅ Đã chuyển trạng thái sang 'Hoàn thành' (Thời gian xử lý: {dur['label']})!", "success")
        else:
            flash(f"🔄 Đã chuyển trạng thái công việc sang '{WORKLOG_STATUS_LABELS.get(nxt, nxt)}'!", "success")
    conn.close()
    return redirect(url_for('admin_panel', tab='worklog'))


@app.route('/admin/worklog/delete/<int:log_id>', methods=['POST'])
@admin_required
def delete_worklog(log_id):
    """Xóa lẻ 1 bản ghi nhật ký công việc."""
    conn = get_db_connection()
    conn.execute("DELETE FROM work_logs WHERE id = ?", (log_id,))
    conn.commit()
    conn.close()
    flash("🗑️ Đã xóa bản ghi công việc thành công!", "success")
    return redirect(url_for('admin_panel', tab='worklog'))


@app.route('/admin/worklog/bulk-delete', methods=['POST'])
@admin_required
def bulk_delete_worklogs():
    """Xóa hàng loạt hoặc Chọn xóa tất cả bản ghi nhật ký công việc."""
    selected_ids = [int(i) for i in request.form.getlist('selected_ids') if str(i).isdigit()]
    if selected_ids:
        conn = get_db_connection()
        placeholders = ','.join(['?'] * len(selected_ids))
        conn.execute(f"DELETE FROM work_logs WHERE id IN ({placeholders})", selected_ids)
        conn.commit()
        conn.close()
        flash(f"🗑️ Đã xóa {len(selected_ids)} công việc được chọn khỏi Nhật ký!", "success")
    else:
        flash("⚠️ Chưa có công việc nào được chọn để xóa.", "warning")
    return redirect(url_for('admin_panel', tab='worklog'))


@app.route('/admin/worklog/export', methods=['GET'])
@admin_required
def export_worklog_excel():
    """Xuất file Excel (.xlsx) Nhật ký công việc thường nhật kèm cột Ghi chú."""
    conn = get_db_connection()
    rows = conn.execute("SELECT * FROM work_logs ORDER BY work_date DESC, id DESC").fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Nhat Ky Cong Viec"
    ws.views.sheetView[0].showGridLines = True

    font_title = Font(name="Calibri", size=14, bold=True, color="0F2942")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="475569")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill("solid", fgColor="0F2942")
    fill_note_header = PatternFill("solid", fgColor="0D9488")
    font_body = Font(name="Calibri", size=10, color="1F2937")
    font_bold = Font(name="Calibri", size=10, bold=True, color="1F2937")
    fill_note_cell = PatternFill("solid", fgColor="FFFBEB")

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )

    ws.merge_cells("A1:I1")
    ws["A1"] = "SỔ NHẬT KÝ CÔNG VIỆC QUẢN TRỊ HỆ THỐNG 8 PHÒNG MÁY & VĂN PHÒNG"
    ws["A1"].font = font_title
    ws["A1"].alignment = align_center

    ws.merge_cells("A2:I2")
    ws["A2"] = f"Hệ thống Phòng máy (5.1, 5.2, 5.3, 6.1, 6.2, 6.3, 6.5, 6.6) • Ngày xuất: {get_vn_now_str('%d/%m/%Y %H:%M')}"
    ws["A2"].font = font_subtitle
    ws["A2"].alignment = align_center

    headers = [
        "STT", "Ngày thực hiện", "Ca làm việc", "Danh mục công việc",
        "Phòng máy / Phạm vi", "Nội dung công việc chi tiết",
        "Ghi chú (Notes)", "Mức ưu tiên", "Trạng thái", "Số ngày xử lý"
    ]
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.font = font_header
        cell.fill = fill_note_header if col_idx == 7 else fill_header
        cell.alignment = align_center
        cell.border = thin_border
    ws.row_dimensions[4].height = 28

    for idx, r in enumerate(rows, 1):
        row_num = 4 + idx
        cat_label = WORKLOG_CATEGORY_LABELS.get(r['category'], r['category'])
        pri_label = WORKLOG_PRIORITY_LABELS.get(r['priority'], r['priority'])
        st_label = WORKLOG_STATUS_LABELS.get(r['status'], r['status'])
        dur_info = calculate_worklog_duration(r['work_date'], r['completed_date'], r['status'])

        row_vals = [
            (idx, align_center, font_body),
            (r['work_date'], align_center, font_bold),
            (r['shift_name'], align_center, font_body),
            (cat_label, align_left, font_bold),
            (r['target_rooms'], align_center, font_bold),
            (r['content'], align_left, font_body),
            (r['notes'] or '', align_left, font_body),
            (pri_label, align_center, font_body),
            (st_label, align_center, font_bold),
            (dur_info['label'], align_center, font_body)
        ]
        for c_idx, (val, al, fn) in enumerate(row_vals, 1):
            c = ws.cell(row=row_num, column=c_idx, value=val)
            c.alignment = al
            c.font = fn
            c.border = thin_border
            if c_idx == 7 and val:
                c.fill = fill_note_cell
        ws.row_dimensions[row_num].height = 26

    col_widths = [6, 14, 13, 28, 20, 44, 38, 14, 16, 16]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"Nhat_Ky_Cong_Viec_Phong_May_{get_vn_today().strftime('%Y%m%d')}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route('/api/deploy-checklist/update', methods=['POST'])
@admin_required
def api_update_deploy_checklist():
    """API lưu tức thì tiến độ tích chọn 23 bước SOP Deploy và Ghi chú của từng phòng máy."""
    data = request.get_json(silent=True) or {}
    campaign_name = (data.get('campaign_name') or 'HK1 (2026-2027) - Deploy Hệ thống chuẩn').strip()
    room = (data.get('room') or '5.1').strip()
    checked_steps = data.get('checked_steps', [])
    if not isinstance(checked_steps, list):
        checked_steps = []
    notes = (data.get('notes') or '').strip()
    updated_by = get_current_user_email() or 'Admin'
    now_short = get_vn_now_str('%H:%M %d/%m/%Y')

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO deployment_checklists (campaign_name, room, checked_steps, notes, updated_by, updated_at)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(campaign_name, room) DO UPDATE SET
            checked_steps = excluded.checked_steps,
            notes = excluded.notes,
            updated_by = excluded.updated_by,
            updated_at = excluded.updated_at
    ''', (campaign_name, room, json.dumps(checked_steps), notes, updated_by, now_short))
    conn.commit()
    conn.close()

    return jsonify({
        'success': True,
        'room': room,
        'checked_count': len(checked_steps),
        'updated_at': now_short,
        'updated_by': updated_by
    })


@app.route('/api/deploy-checklist/copy-phase-a-all', methods=['POST'])
@admin_required
def api_copy_phase_a_all():
    """API đánh dấu hoàn tất Phần A (11 bước Master Image) cho toàn bộ 8 phòng trong đợt triển khai."""
    data = request.get_json(silent=True) or {}
    campaign_name = (data.get('campaign_name') or 'HK1 (2026-2027) - Deploy Hệ thống chuẩn').strip()
    phase_a_ids = ['A0', 'A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7', 'A8', 'A9', 'A10']
    updated_by = get_current_user_email() or 'Admin'
    now_short = get_vn_now_str('%H:%M %d/%m/%Y')

    conn = get_db_connection()
    updated_map = {}

    for r_code in ROOMS_LIST:
        row = conn.execute(
            "SELECT checked_steps, notes FROM deployment_checklists WHERE campaign_name = ? AND room = ?",
            (campaign_name, r_code)
        ).fetchone()
        existing = []
        cur_note = ''
        if row:
            cur_note = row['notes'] or ''
            try:
                existing = json.loads(row['checked_steps'] or '[]')
            except Exception:
                existing = []
        merged = list(dict.fromkeys(existing + phase_a_ids))
        conn.execute('''
            INSERT INTO deployment_checklists (campaign_name, room, checked_steps, notes, updated_by, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(campaign_name, room) DO UPDATE SET
                checked_steps = excluded.checked_steps,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
        ''', (campaign_name, r_code, json.dumps(merged), cur_note, updated_by, now_short))
        updated_map[r_code] = {
            'room': r_code,
            'checked': merged,
            'notes': cur_note,
            'updated_by': updated_by,
            'updated_at': now_short
        }

    conn.commit()
    conn.close()
    return jsonify({'success': True, 'room_map': updated_map, 'updated_at': now_short})


@app.route('/admin/deploy-checklist/campaign/add', methods=['POST'])
@admin_required
def add_deploy_campaign():
    """Khởi tạo một đợt triển khai (Deploy Campaign) mới cho 8 phòng máy."""
    campaign_name = (request.form.get('campaign_name') or '').strip()
    if not campaign_name:
        flash("⚠️ Vui lòng nhập tên đợt triển khai mới!", "warning")
        return redirect(url_for('admin_panel', tab='worklog', wl_view='deploy'))

    now_short = get_vn_now_str('%H:%M %d/%m/%Y')
    updated_by = get_current_user_email() or 'Admin'
    conn = get_db_connection()
    for r_code in ROOMS_LIST:
        conn.execute('''
            INSERT OR IGNORE INTO deployment_checklists (campaign_name, room, checked_steps, notes, updated_by, updated_at)
            VALUES (?, ?, '[]', '', ?, ?)
        ''', (campaign_name, r_code, updated_by, now_short))
    conn.commit()
    conn.close()

    flash(f"🚀 Đã khởi tạo đợt triển khai '{campaign_name}' cho 8 phòng máy!", "success")
    return redirect(url_for('admin_panel', tab='worklog', wl_view='deploy', deploy_campaign=campaign_name))


@app.route('/admin/deploy-checklist/campaign/delete', methods=['POST'])
@admin_required
def delete_deploy_campaign():
    """Xóa một đợt triển khai (Deploy Campaign) khỏi hệ thống."""
    campaign_name = (request.form.get('campaign_name') or '').strip()
    if campaign_name:
        conn = get_db_connection()
        conn.execute("DELETE FROM deployment_checklists WHERE campaign_name = ?", (campaign_name,))
        conn.commit()
        conn.close()
        flash(f"🗑️ Đã xóa đợt triển khai '{campaign_name}'!", "success")
    return redirect(url_for('admin_panel', tab='worklog', wl_view='deploy'))


@app.route('/api/deploy-checklist/log-to-worklog', methods=['POST'])
@admin_required
def api_log_deploy_to_worklog():
    """Ghi nhận nhanh tiến độ Deploy của phòng đang chọn vào Bảng Nhật ký công việc hằng ngày."""
    data = request.get_json(silent=True) or {}
    campaign_name = (data.get('campaign_name') or '').strip()
    room = (data.get('room') or '5.1').strip()
    done_count = int(data.get('done_count') or 0)
    total_count = int(data.get('total_count') or 23)
    notes = (data.get('notes') or '').strip()

    pct = int(round((done_count / max(1, total_count)) * 100))
    status = 'completed' if done_count >= total_count else 'in_progress'
    today_iso = get_vn_today_iso()
    created_by = get_current_user_email() or 'Admin'

    content = (
        f"[Deploy Hệ Thống - {campaign_name}] Triển khai Acronis Master Image & Clonezilla Lite Server "
        f"Phòng {room}: Đạt {done_count}/{total_count} bước ({pct}%)"
    )
    final_note = notes if notes else f"Thực hiện theo SOP 23 bước (Acronis Recovery + Clonezilla Lite Server + Cấu hình máy GV)"

    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO work_logs (work_date, shift_name, category, target_rooms, content, notes, priority, status, created_by, created_at)
        VALUES (?, 'Cả ngày', 'vmware', ?, ?, ?, 'high', ?, ?, ?)
    ''', (today_iso, room, content, final_note, status, created_by, get_vn_now_iso()))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()

    return jsonify({
        'success': True,
        'log_id': new_id,
        'message': f"Đã ghi kết quả Deploy Phòng {room} ({done_count}/{total_count} bước) vào Nhật ký công việc!"
    })


@app.route('/admin/email-config', methods=['POST'])
@admin_required
def save_email_config():
    """Lưu cấu hình gửi Email tự động (Gmail SMTP App Password)."""
    smtp_enabled = '1' if request.form.get('smtp_enabled') == '1' else '0'
    admin_notify_enabled = '1' if request.form.get('admin_notify_enabled') == '1' else '0'
    smtp_email = (request.form.get('smtp_email') or 'mlhang@hcmus.edu.vn').strip()
    smtp_password = (request.form.get('smtp_password') or '').strip()
    smtp_sender_name = (request.form.get('smtp_sender_name') or 'Hệ thống Phòng máy B4.2 - Phòng QTTB').strip()
    return_tab = (request.form.get('return_tab') or 'settings').strip()

    conn = get_db_connection()
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('smtp_enabled', ?)", (smtp_enabled,))
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('admin_notify_enabled', ?)", (admin_notify_enabled,))
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('smtp_email', ?)", (smtp_email,))
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('smtp_sender_name', ?)", (smtp_sender_name,))
    if smtp_password:
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('smtp_password', ?)", (smtp_password,))
    conn.commit()
    conn.close()

    flash("Đã lưu cấu hình Gửi Email tự động thành công!", "success")
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/email-test', methods=['POST'])
@admin_required
def test_email_config():
    """API kiểm tra kết nối Gmail SMTP và gửi 1 email test tới hộp thư chỉ định."""
    data = request.get_json(silent=True) or {}
    test_to = (data.get('to_email') or get_current_user_email() or 'mlhang@hcmus.edu.vn').strip()
    smtp_email = (data.get('smtp_email') or '').strip()
    smtp_password = (data.get('smtp_password') or '').strip()
    smtp_sender_name = (data.get('smtp_sender_name') or 'Hệ thống Phòng máy B4.2 - Phòng QTTB').strip()

    conn = get_db_connection()
    saved_cfg = get_email_settings(conn=conn)
    conn.close()

    effective_cfg = {
        'enabled': True,
        'email': smtp_email or saved_cfg['email'],
        'password': smtp_password or saved_cfg['password'],
        'sender_name': smtp_sender_name or saved_cfg['sender_name']
    }

    sample_rec = {
        'requester_name': get_current_user_name() or 'Quản trị viên QTTB',
        'department': 'Phòng Quản trị Thiết bị',
        'room': '5.1',
        'day_of_week': 2,
        'start_period': 1,
        'end_period': 5,
        'subject_name': 'Kiểm tra hệ thống gửi Email tự động',
        'class_code': 'TEST-B42',
        'purpose': 'Kiểm tra kết nối SMTP trả kết quả tự động cho giảng viên',
        'study_period': get_vn_today().strftime('%d/%m/%Y'),
        'email': test_to
    }
    subject, html_body, text_body = build_request_notification_email(
        req_type='booking',
        record=sample_rec,
        new_status='Processing',
        admin_note='Đây là email kiểm tra kết nối từ Hệ thống Quản lý Phòng máy B4.2. Cấu hình SMTP hoạt động tốt!',
        dashboard_url=url_for('my_dashboard', _external=True)
    )
    ok, msg = send_smtp_email_sync(test_to, subject, html_body, text_body, email_cfg=effective_cfg)
    return jsonify({'success': ok, 'message': msg})


@app.route('/admin/toggle-booking-status', methods=['POST'])
@admin_required
def toggle_booking_status():
    """Bật/Tắt khóa cổng đăng ký mượn phòng và cập nhật nội dung thông báo cho giảng viên."""
    booking_enabled = '1' if request.form.get('booking_enabled') == '1' else '0'
    notice = (request.form.get('booking_disabled_notice') or '').strip()
    return_tab = (request.form.get('return_tab') or 'settings').strip()

    if not notice:
        notice = 'Hệ thống đang tạm khóa đăng ký mượn phòng để Quản trị viên sắp xếp Thời khóa biểu. Quý Thầy/Cô vui lòng quay lại sau!'

    conn = get_db_connection()
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('booking_enabled', ?)", (booking_enabled,))
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('booking_disabled_notice', ?)", (notice,))
    conn.commit()
    conn.close()

    status_str = "MỞ nhận đơn" if booking_enabled == '1' else "TẠM KHÓA đăng ký"
    flash(f"Đã cập nhật trạng thái Cổng đăng ký mượn phòng: {status_str} thành công!", "success")
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/update-teacher-passcode', methods=['POST'])
@admin_required
def update_teacher_passcode():
    """Cập nhật Mã Passcode nội bộ dành cho Thầy/Cô dùng Gmail cá nhân."""
    new_passcode = (request.form.get('teacher_passcode') or '').strip()
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    if not new_passcode:
        flash("Mã Passcode không được để trống.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    conn = get_db_connection()
    conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES ('teacher_passcode', ?)", (new_passcode,))
    conn.commit()
    conn.close()
    flash(f"Đã cập nhật Mã Passcode Giảng viên thành công: {new_passcode}", "success")
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/delete-verified-user/<int:user_id>', methods=['POST'])
@admin_required
def delete_verified_user(user_id):
    """Thu hồi quyền Giảng viên của một tài khoản Gmail."""
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    conn = get_db_connection()
    row = conn.execute("SELECT email FROM verified_users WHERE id = ?", (user_id,)).fetchone()
    if row:
        conn.execute("DELETE FROM verified_users WHERE id = ?", (user_id,))
        conn.commit()
        flash(f"Đã thu hồi xác thực Giảng viên của tài khoản {row['email']}.", "info")
    conn.close()
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/add-verified-user', methods=['POST'])
@admin_required
def add_verified_user():
    """Admin chủ động thêm xác thực cho tài khoản Giảng viên dùng Gmail."""
    email = (request.form.get('email') or '').strip().lower()
    full_name = (request.form.get('full_name') or '').strip()
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    if not email or '@' not in email:
        flash("Địa chỉ email không hợp lệ.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    conn = get_db_connection()
    try:
        conn.execute(
            "INSERT OR REPLACE INTO verified_users (email, full_name, verified_by, verified_at) VALUES (?, ?, 'admin', ?)",
            (email, full_name or email.split('@')[0], get_vn_now_iso())
        )
        conn.commit()
        flash(f"Đã cấp quyền Giảng viên thành công cho tài khoản {email}.", "success")
    except Exception as e:
        flash(f"Lỗi: {e}", "danger")
    finally:
        conn.close()
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/block-user', methods=['POST'])
@admin_required
def block_user_account():
    """Khóa tài khoản vĩnh viễn (1-Click Block User) trên trang Admin."""
    email = (request.form.get('email') or '').strip().lower()
    reason = (request.form.get('reason') or 'Biểu hiện bất thường / Spam hệ thống').strip()
    return_tab = (request.form.get('return_tab') or 'requests').strip()

    if not email or '@' not in email:
        flash("Địa chỉ email cần khóa không hợp lệ.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    if email in get_all_admin_emails():
        flash("Không thể khóa tài khoản thuộc danh sách Phân quyền Quản trị (Admin / Contributor)!", "danger")
        return redirect(url_for('admin_panel', tab=return_tab))

    admin_email = get_current_user_email() or 'Admin'
    conn = get_db_connection()
    try:
        conn.execute(
            "INSERT OR REPLACE INTO blocked_users (email, reason, blocked_by, blocked_at) VALUES (?, ?, ?, ?)",
            (email, reason, admin_email, get_vn_now_iso())
        )
        # Đồng thời thu hồi quyền xác minh Passcode nếu có
        conn.execute("DELETE FROM verified_users WHERE LOWER(email) = LOWER(?)", (email,))
        conn.commit()
        flash(f"🚫 Đã khóa vĩnh viễn tài khoản {email} thành công!", "danger")
    except Exception as e:
        flash(f"Lỗi khi khóa tài khoản: {e}", "danger")
    finally:
        conn.close()

    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/unblock-user/<int:block_id>', methods=['POST'])
@admin_required
def unblock_user_account(block_id):
    """Mở khóa tài khoản đã bị chặn."""
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    conn = get_db_connection()
    row = conn.execute("SELECT email FROM blocked_users WHERE id = ?", (block_id,)).fetchone()
    if row:
        conn.execute("DELETE FROM blocked_users WHERE id = ?", (block_id,))
        conn.commit()
        flash(f"🔓 Đã mở khóa tài khoản {row['email']} thành công.", "success")
    conn.close()
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/permissions/add', methods=['POST'])
@admin_required
def add_admin_permission():
    """Super Admin thêm tài khoản Contributor (Chỉ xem, không có quyền chỉnh sửa/duyệt/xóa)."""
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    current_email = (get_current_user_email() or '').strip().lower()
    if current_email != SUPER_ADMIN_EMAIL.lower():
        flash("🔒 Chỉ Super Admin (mlhang@hcmus.edu.vn) mới có quyền thêm hoặc thay đổi phân quyền!", "danger")
        return redirect(url_for('admin_panel', tab=return_tab))

    email = (request.form.get('email') or '').strip().lower()
    note = (request.form.get('note') or '').strip()

    if not email or '@' not in email:
        flash("Vui lòng nhập địa chỉ email hợp lệ.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    if email == SUPER_ADMIN_EMAIL.lower():
        flash(f"Tài khoản {SUPER_ADMIN_EMAIL} mặc định là Super Admin (Toàn quyền).", "info")
        return redirect(url_for('admin_panel', tab=return_tab))

    conn = get_db_connection()
    try:
        conn.execute('''
            INSERT INTO admin_permissions (email, role, note, added_by, created_at)
            VALUES (?, 'contributor', ?, ?, ?)
            ON CONFLICT(email) DO UPDATE SET
                role = 'contributor',
                note = excluded.note,
                added_by = excluded.added_by
        ''', (email, note or 'Contributor - Chỉ xem (Không có quyền duyệt/sửa/xóa)', current_email, get_vn_now_iso()))
        # Nếu tài khoản đang nằm trong danh sách khóa thì gỡ khóa để vào xem được
        conn.execute("DELETE FROM blocked_users WHERE LOWER(email) = LOWER(?)", (email,))
        conn.commit()
        flash(f"✅ Đã cấp quyền Contributor (Chỉ xem) cho tài khoản {email} thành công!", "success")
    except Exception as e:
        flash(f"Lỗi khi thêm phân quyền: {e}", "danger")
    finally:
        conn.close()

    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/permissions/delete/<int:perm_id>', methods=['POST'])
@admin_required
def delete_admin_permission(perm_id):
    """Super Admin thu hồi quyền Contributor của một email."""
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    current_email = (get_current_user_email() or '').strip().lower()
    if current_email != SUPER_ADMIN_EMAIL.lower():
        flash("🔒 Chỉ Super Admin (mlhang@hcmus.edu.vn) mới có quyền thu hồi phân quyền!", "danger")
        return redirect(url_for('admin_panel', tab=return_tab))

    conn = get_db_connection()
    row = conn.execute("SELECT email, role FROM admin_permissions WHERE id = ?", (perm_id,)).fetchone()
    if not row:
        conn.close()
        flash("Không tìm thấy mục phân quyền cần xóa.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    if (row['email'] or '').strip().lower() == SUPER_ADMIN_EMAIL.lower() or row['role'] == 'super_admin':
        conn.close()
        flash(f"Không thể xóa quyền Super Admin mặc định ({SUPER_ADMIN_EMAIL})!", "danger")
        return redirect(url_for('admin_panel', tab=return_tab))

    conn.execute("DELETE FROM admin_permissions WHERE id = ?", (perm_id,))
    conn.commit()
    conn.close()
    flash(f"🗑️ Đã thu hồi quyền Contributor của tài khoản {row['email']}.", "info")
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/approve-cancellation/<int:cancellation_id>', methods=['POST'])
@admin_required
def approve_cancellation(cancellation_id):
    """Cập nhật trạng thái thông báo nghỉ gấp (Đã tiếp nhận / Đã duyệt) từ Dropdown và gửi email thông báo cho giảng viên."""
    new_status = (request.form.get('status') or 'Approved').strip()
    if new_status not in ('Processing', 'Approved'):
        new_status = 'Processing'
    admin_note = request.form.get('admin_note', '').strip()

    conn = get_db_connection()
    rec = conn.execute("SELECT * FROM cancellations WHERE id = ?", (cancellation_id,)).fetchone()
    email_suffix = ""
    if rec:
        final_note = admin_note if admin_note else (rec['admin_note'] or '')
        conn.execute(
            "UPDATE cancellations SET status = ?, admin_note = ? WHERE id = ?",
            (new_status, final_note, cancellation_id)
        )
        conn.commit()
        email_suffix = notify_user_on_status_change('cancellation', rec, new_status, admin_note=final_note, conn=conn)
    conn.close()

    status_label = "Đã duyệt" if new_status == 'Approved' else "Đã tiếp nhận"
    flash(f"Đã cập nhật trạng thái báo nghỉ: {status_label}.{email_suffix}", "success")
    return redirect(url_for('admin_panel', tab='cancellations'))

@app.route('/admin/delete-cancellation/<int:cancellation_id>', methods=['POST'])
@admin_required
def delete_cancellation(cancellation_id):
    """Xóa một thông báo nghỉ gấp."""
    conn = get_db_connection()
    conn.execute("DELETE FROM cancellations WHERE id = ?", (cancellation_id,))
    conn.commit()
    conn.close()
    flash("Đã xóa thông báo nghỉ thành công.", "success")
    return redirect(url_for('admin_panel', tab='cancellations'))

@app.route('/admin/bulk-delete-cancellations', methods=['POST'])
@admin_required
def bulk_delete_cancellations():
    """Xóa hàng loạt thông báo nghỉ gấp đã chọn."""
    selected_ids = [int(i) for i in request.form.getlist('selected_ids') if str(i).isdigit()]
    if selected_ids:
        conn = get_db_connection()
        placeholders = ','.join(['?'] * len(selected_ids))
        conn.execute(f"DELETE FROM cancellations WHERE id IN ({placeholders})", selected_ids)
        conn.commit()
        conn.close()
        flash(f"Đã xóa {len(selected_ids)} thông báo nghỉ được chọn.", "success")
    else:
        flash("Chưa có mục nào được chọn để xóa.", "warning")
    return redirect(url_for('admin_panel', tab='cancellations'))

@app.route('/admin/update-request-status/<int:request_id>', methods=['POST'])
@admin_required
def update_request_status(request_id):
    """Cập nhật trạng thái yêu cầu mượn phòng (Đã tiếp nhận / Đã duyệt / Từ chối) từ Dropdown và gửi email."""
    new_status = (request.form.get('status') or 'Processing').strip()
    if new_status not in ('Processing', 'Approved', 'Rejected'):
        new_status = 'Processing'
    admin_note = request.form.get('admin_note', '').strip()

    conn = get_db_connection()
    req = conn.execute("SELECT * FROM booking_requests WHERE id = ?", (request_id,)).fetchone()
    email_suffix = ""
    if req:
        if new_status == 'Approved' and req['status'] != 'Approved':
            class_code = req['class_code'] if req['class_code'] else 'MƯỢN PHÒNG'
            subject_name = req['subject_name'] if req['subject_name'] else req['purpose']
            department = req['department'] if req['department'] else req['requester_name']
            study_period = normalize_study_period_str(req['study_period']) if req['study_period'] else get_vn_today().strftime('%d/%m/%Y')

            conn.execute('''
                INSERT INTO schedules (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, is_ended_early)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, 0)
            ''', (req['room'], req['day_of_week'], req['start_period'], req['end_period'], class_code, subject_name, department, study_period))

        final_note = admin_note if admin_note else (req['admin_note'] or '')
        conn.execute(
            "UPDATE booking_requests SET status = ?, admin_note = ? WHERE id = ?",
            (new_status, final_note, request_id)
        )
        conn.commit()
        email_suffix = notify_user_on_status_change('booking', req, new_status, admin_note=final_note, conn=conn)

    conn.close()
    status_map = {
        'Processing': ('Đã tiếp nhận', 'info'),
        'Approved': ('Đã duyệt', 'success'),
        'Rejected': ('Từ chối', 'danger')
    }
    st_label, flash_cat = status_map.get(new_status, ('Đã tiếp nhận', 'info'))
    flash(f"Đã cập nhật trạng thái yêu cầu mượn phòng sang '{st_label}'.{email_suffix}", flash_cat)
    return redirect(url_for('admin_panel', tab='requests'))

@app.route('/admin/delete-request/<int:request_id>', methods=['POST'])
@admin_required
def delete_request(request_id):
    """Xóa một yêu cầu mượn phòng khỏi danh sách."""
    conn = get_db_connection()
    conn.execute("DELETE FROM booking_requests WHERE id = ?", (request_id,))
    conn.commit()
    conn.close()
    flash("Đã xóa yêu cầu mượn phòng thành công.", "success")
    return redirect(url_for('admin_panel', tab='requests'))

@app.route('/admin/bulk-delete-requests', methods=['POST'])
@admin_required
def bulk_delete_requests():
    """Xóa hàng loạt yêu cầu mượn phòng đã chọn."""
    selected_ids = [int(i) for i in request.form.getlist('selected_ids') if str(i).isdigit()]
    if selected_ids:
        conn = get_db_connection()
        placeholders = ','.join(['?'] * len(selected_ids))
        conn.execute(f"DELETE FROM booking_requests WHERE id IN ({placeholders})", selected_ids)
        conn.commit()
        conn.close()
        flash(f"Đã xóa {len(selected_ids)} yêu cầu mượn phòng được chọn.", "success")
    else:
        flash("Chưa có mục nào được chọn để xóa.", "warning")
    return redirect(url_for('admin_panel', tab='requests'))

@app.route('/admin/schedule/<int:schedule_id>/toggle_early_end', methods=['POST'])
@admin_required
def toggle_early_end(schedule_id):
    """Đánh dấu Kết thúc môn sớm (Khóa cửa phòng & Giải phóng phòng trống) hoặc Khôi phục lại lịch."""
    return_tab = request.form.get('return_tab', 'schedules')
    room = request.form.get('room', '5.1')
    timetable_date = request.form.get('timetable_date', '')
    timetable_day = request.form.get('timetable_day', 'all')
    schedule_filter = request.form.get('schedule_filter', 'all')

    conn = get_db_connection()
    row = conn.execute("SELECT * FROM schedules WHERE id = ?", (schedule_id,)).fetchone()
    if row:
        current_ended = int(row['is_ended_early'] or 0)
        if current_ended == 0:
            today_str = get_vn_today().strftime('%d/%m/%Y')
            conn.execute(
                "UPDATE schedules SET is_ended_early = 1, ended_early_date = ? WHERE id = ?",
                (today_str, schedule_id)
            )
            conn.commit()
            flash(f"🔒 Đã đánh dấu kết thúc sớm môn '{row['subject_name']}' (P.{row['room']}). Ca máy này đã chuyển sang Khóa cửa và giải phóng phòng trống!", "warning")
        else:
            conn.execute(
                "UPDATE schedules SET is_ended_early = 0, ended_early_date = NULL WHERE id = ?",
                (schedule_id,)
            )
            conn.commit()
            flash(f"🔓 Đã khôi phục lại lịch học môn '{row['subject_name']}' (P.{row['room']}) về trạng thái Mở cửa bình thường.", "success")
    conn.close()

    if return_tab == 'timetable':
        return redirect(url_for('admin_panel', tab='timetable', room=room, timetable_date=timetable_date, timetable_day=timetable_day))
    return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))

@app.route('/admin/schedule/<int:schedule_id>/update_weeks', methods=['POST'])
@admin_required
def update_schedule_weeks(schedule_id):
    """Cập nhật số tuần lặp lại (num_weeks) cho một môn học cụ thể."""
    return_tab = request.form.get('return_tab', 'schedules')
    room = request.form.get('room', '5.1')
    timetable_date = request.form.get('timetable_date', '')
    timetable_day = request.form.get('timetable_day', 'all')
    schedule_filter = request.form.get('schedule_filter', 'all')
    new_weeks = request.form.get('num_weeks', 15, type=int)
    new_weeks = max(1, min(52, new_weeks))

    conn = get_db_connection()
    row = conn.execute("SELECT subject_name, room FROM schedules WHERE id = ?", (schedule_id,)).fetchone()
    if row:
        conn.execute("UPDATE schedules SET num_weeks = ? WHERE id = ?", (new_weeks, schedule_id))
        conn.commit()
        flash(f"Đã cập nhật chu kỳ lặp của môn '{row['subject_name']}' (P.{row['room']}) thành {new_weeks} tuần.", "success")
    conn.close()

    if return_tab == 'timetable':
        return redirect(url_for('admin_panel', tab='timetable', room=room, timetable_date=timetable_date, timetable_day=timetable_day))
    return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))

@app.route('/admin/delete_schedule/<int:schedule_id>', methods=['POST'])
@admin_required
def delete_schedule(schedule_id):
    """Xóa một lịch học khỏi cơ sở dữ liệu."""
    schedule_filter = request.form.get('schedule_filter', 'all')
    conn = get_db_connection()
    row = conn.execute("SELECT subject_name, class_code, room FROM schedules WHERE id = ?", (schedule_id,)).fetchone()
    conn.execute("DELETE FROM schedules WHERE id = ?", (schedule_id,))
    conn.commit()
    conn.close()
    
    if row:
        cls_info = f" - Lớp {row['class_code']}" if row['class_code'] else ""
        flash(f"🗑️ Đã xóa môn '{row['subject_name']}'{cls_info} (P.{row['room']}) khỏi Lịch học.", "success")
    else:
        flash("Đã xóa lịch học thành công.", "success")
    return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))


@app.route('/admin/bulk-delete-schedules', methods=['POST'])
@admin_required
def bulk_delete_schedules():
    """Xóa hàng loạt các môn học được chọn (ví dụ khi Giáo vụ báo hủy môn)."""
    schedule_filter = request.form.get('schedule_filter', 'all')
    selected_ids = [int(i) for i in request.form.getlist('selected_ids') if str(i).isdigit()]
    if selected_ids:
        conn = get_db_connection()
        placeholders = ','.join(['?'] * len(selected_ids))
        conn.execute(f"DELETE FROM schedules WHERE id IN ({placeholders})", selected_ids)
        conn.commit()
        conn.close()
        flash(f"🗑️ Đã xóa {len(selected_ids)} lịch môn học được chọn khỏi Thời khóa biểu!", "success")
    else:
        flash("⚠️ Chưa có môn học nào được chọn để xóa.", "warning")
    return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))

@app.route('/admin/delete_all_schedules', methods=['POST'])
@admin_required
def delete_all_schedules():
    """Xóa tất cả lịch học khỏi cơ sở dữ liệu."""
    conn = get_db_connection()
    conn.execute("DELETE FROM schedules")
    conn.commit()
    conn.close()
    
    flash("Đã xóa toàn bộ lịch học thành công.", "success")
    return redirect(url_for('admin_panel', tab='schedules'))

@app.route('/admin/add_schedule', methods=['POST'])
@admin_required
def add_schedule():
    """Xử lý form Thêm lịch mới thủ công của Admin (hỗ trợ cả thêm 1 môn hoặc thêm danh sách nhiều môn)."""
    return_tab = (request.form.get('return_tab') or 'schedules').strip()
    if return_tab not in ('schedules', 'timetable'):
        return_tab = 'schedules'

    bulk_json_raw = (request.form.get('bulk_items_json') or '').strip()
    items_to_insert = []

    if bulk_json_raw:
        try:
            parsed_list = json.loads(bulk_json_raw)
            if isinstance(parsed_list, list):
                items_to_insert = parsed_list
        except Exception:
            items_to_insert = []

    if not items_to_insert:
        items_to_insert = [{
            'room': request.form.get('room'),
            'day_of_week': request.form.get('day_of_week'),
            'start_period': request.form.get('start_period'),
            'end_period': request.form.get('end_period'),
            'subject_name': request.form.get('subject_name'),
            'class_code': request.form.get('class_code'),
            'department': request.form.get('department'),
            'study_period': request.form.get('study_period', ''),
            'num_weeks': request.form.get('num_weeks', 15),
            'notes': request.form.get('notes', '')
        }]

    validated_rows = []
    for idx, item in enumerate(items_to_insert, 1):
        room = normalize_room_code(item.get('room'))
        try:
            day_of_week = int(item.get('day_of_week'))
            start_period = float(item.get('start_period'))
            end_period = float(item.get('end_period'))
            num_weeks = max(1, min(52, int(item.get('num_weeks') or 15)))
        except (ValueError, TypeError):
            flash(f"Dòng #{idx}: Thông tin Thứ hoặc Tiết học không hợp lệ!", "danger")
            return redirect(url_for('admin_panel', tab=return_tab))

        if start_period >= end_period:
            flash(f"Dòng #{idx}: Tiết bắt đầu phải nhỏ hơn tiết kết thúc!", "danger")
            return redirect(url_for('admin_panel', tab=return_tab))
        if start_period < 1 or end_period > 10:
            flash(f"Dòng #{idx}: Tiết học phải nằm trong khoảng từ 1 đến 10!", "danger")
            return redirect(url_for('admin_panel', tab=return_tab))

        subject_name = (item.get('subject_name') or '').strip()
        if not room or not subject_name:
            flash(f"Dòng #{idx}: Vui lòng nhập đầy đủ Phòng và Tên môn học!", "danger")
            return redirect(url_for('admin_panel', tab=return_tab))

        class_code = (item.get('class_code') or '').strip()
        department = (item.get('department') or '').strip()
        study_period = normalize_study_period_str(item.get('study_period', ''))
        notes = (item.get('notes') or '').strip()

        validated_rows.append((
            room, day_of_week, start_period, end_period,
            class_code, subject_name, department, study_period, num_weeks, notes
        ))

    conn = get_db_connection()
    for row_vals in validated_rows:
        conn.execute('''
            INSERT INTO schedules (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, is_ended_early, notes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)
        ''', row_vals)
    conn.commit()
    conn.close()

    last_room = validated_rows[-1][0] if validated_rows else '5.1'
    if len(validated_rows) == 1:
        r0 = validated_rows[0]
        flash(f"Đã thêm lịch môn '{r0[5]}' vào Phòng {r0[0]} (lặp {r0[8]} tuần) thành công.", "success")
    else:
        flash(f"Đã thêm thành công {len(validated_rows)} môn học vào Thời khóa biểu!", "success")

    if return_tab == 'timetable':
        return redirect(url_for('admin_panel', tab='timetable', room=last_room))
    return redirect(url_for('admin_panel', tab='schedules'))


@app.route('/admin/edit_schedule/<int:schedule_id>', methods=['POST'])
@admin_required
def edit_schedule(schedule_id):
    """Cập nhật thông tin chi tiết một môn học trong bảng Lịch học."""
    schedule_filter = (request.form.get('schedule_filter') or 'all').strip()
    room = normalize_room_code(request.form.get('room'))
    try:
        day_of_week = int(request.form.get('day_of_week'))
        start_period = float(request.form.get('start_period'))
        end_period = float(request.form.get('end_period'))
        num_weeks = max(1, min(52, int(request.form.get('num_weeks') or 15)))
    except (ValueError, TypeError):
        flash("Thông tin Thứ, Tiết học hoặc Số tuần không hợp lệ!", "danger")
        return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))

    if start_period >= end_period:
        flash("Tiết bắt đầu phải nhỏ hơn tiết kết thúc!", "danger")
        return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))
    if start_period < 1 or end_period > 10:
        flash("Tiết phải nằm trong khoảng từ 1 đến 10!", "danger")
        return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))

    subject_name = (request.form.get('subject_name') or '').strip()
    class_code = (request.form.get('class_code') or '').strip()
    department = (request.form.get('department') or '').strip()
    study_period = normalize_study_period_str(request.form.get('study_period', ''))
    notes = (request.form.get('notes') or '').strip()

    conn = get_db_connection()
    conn.execute('''
        UPDATE schedules
        SET room = ?, day_of_week = ?, start_period = ?, end_period = ?,
            class_code = ?, subject_name = ?, department = ?, study_period = ?,
            num_weeks = ?, notes = ?
        WHERE id = ?
    ''', (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, notes, schedule_id))
    conn.commit()
    conn.close()

    flash(f"Đã cập nhật lịch môn '{subject_name}' (Phòng {room}, Thứ {day_of_week}) thành công.", "success")
    return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))


@app.route('/admin/import_schedule', methods=['POST'])
@admin_required
def import_schedule():
    """Xử lý upload file Excel/CSV và import hàng loạt vào Database."""
    if 'file' not in request.files:
        flash("Không tìm thấy file tải lên.", "danger")
        return redirect(url_for('admin_panel', tab='schedules'))
        
    file = request.files['file']
    default_num_weeks = request.form.get('default_num_weeks', 15, type=int)
    default_num_weeks = max(1, min(52, default_num_weeks))
    
    if file.filename == '':
        flash("Chưa chọn file nào.", "warning")
        return redirect(url_for('admin_panel', tab='schedules'))

    if file:
        try:
            filename = secure_filename(file.filename)
            if filename.endswith('.csv'):
                df = pd.read_csv(file)
            elif filename.endswith(('.xls', '.xlsx')):
                df = pd.read_excel(file)
            else:
                flash("Định dạng file không được hỗ trợ. Chỉ nhận CSV hoặc Excel.", "danger")
                return redirect(url_for('admin_panel', tab='schedules'))

            df = df.fillna('')
            
            conn = get_db_connection()
            count = 0
            
            for _, row in df.iterrows():
                room = str(row.get('Phong', '')).strip()
                day_of_week = row.get('Thu', '')
                start_period = row.get('Tiet_BD', '')
                end_period = row.get('Tiet_KT', '')
                class_code = str(row.get('Ma_Lop', '')).strip()
                subject_name = str(row.get('Ten_Mon', '')).strip()
                department = str(row.get('Khoa', '')).strip()
                raw_period = row.get('Giai_Doan', '')
                study_period = normalize_study_period_str(raw_period)
                notes = str(row.get('Ghi_Chu', '') or row.get('Ghi_chu', '') or '').strip()
                
                if not room or not day_of_week or start_period == '' or end_period == '':
                    continue

                try:
                    day_val = int(day_of_week)
                    start_val = float(start_period)
                    end_val = float(end_period)
                except ValueError:
                    continue

                # Kiểm tra trùng lịch (cùng phòng, thứ, tiết và cùng giai đoạn bắt đầu)
                existing = conn.execute('''
                    SELECT id FROM schedules
                    WHERE room = ? AND day_of_week = ? AND start_period = ? AND end_period = ? AND COALESCE(study_period, '') = ?
                ''', (room, day_val, start_val, end_val, study_period)).fetchone()
                if existing:
                    continue

                conn.execute('''
                    INSERT INTO schedules (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, is_ended_early, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)
                ''', (room, day_val, start_val, end_val, class_code, subject_name, department, study_period, default_num_weeks, notes))
                count += 1
                
            conn.commit()
            conn.close()
            
            flash(f"Đã import thành công {count} dòng lịch học (chu kỳ lặp {default_num_weeks} tuần) vào hệ thống!", "success")
            
        except Exception as e:
            flash(f"Có lỗi xảy ra khi đọc file: {str(e)}", "danger")

    return redirect(url_for('admin_panel', tab='schedules'))

@app.route('/update_issue_status/<int:issue_id>', methods=['POST'])
@admin_required
def update_issue_status(issue_id):
    new_status = (request.form.get('status') or 'Processing').strip()
    if new_status == 'Approved':
        new_status = 'Resolved'
    if new_status not in ('Processing', 'Resolved'):
        new_status = 'Processing'
    admin_note = request.form.get('admin_note', '').strip()
    conn = get_db_connection()
    iss = conn.execute("SELECT * FROM issue_reports WHERE id = ?", (issue_id,)).fetchone()
    email_suffix = ""
    if iss:
        final_note = admin_note if admin_note else (iss['admin_note'] or '')
        conn.execute('UPDATE issue_reports SET status = ?, admin_note = ? WHERE id = ?', (new_status, final_note, issue_id))
        conn.commit()
        email_suffix = notify_user_on_status_change('issue', iss, new_status, admin_note=final_note, conn=conn)
    conn.close()
    status_label = "Đã xong" if new_status == 'Resolved' else "Đã tiếp nhận"
    flash(f"Đã cập nhật trạng thái sự cố: {status_label}.{email_suffix}", "success")
    return redirect(url_for('admin_panel', tab='issues'))

@app.route('/admin/delete-issue/<int:issue_id>', methods=['POST'])
@admin_required
def delete_issue(issue_id):
    """Xóa một báo cáo sự cố khỏi danh sách."""
    conn = get_db_connection()
    conn.execute("DELETE FROM issue_reports WHERE id = ?", (issue_id,))
    conn.commit()
    conn.close()
    flash("Đã xóa báo cáo sự cố thành công.", "success")
    return redirect(url_for('admin_panel', tab='issues'))

@app.route('/admin/bulk-delete-issues', methods=['POST'])
@admin_required
def bulk_delete_issues():
    """Xóa hàng loạt báo cáo sự cố đã chọn."""
    selected_ids = [int(i) for i in request.form.getlist('selected_ids') if str(i).isdigit()]
    if selected_ids:
        conn = get_db_connection()
        placeholders = ','.join(['?'] * len(selected_ids))
        conn.execute(f"DELETE FROM issue_reports WHERE id IN ({placeholders})", selected_ids)
        conn.commit()
        conn.close()
        flash(f"Đã xóa {len(selected_ids)} báo cáo sự cố được chọn.", "success")
    else:
        flash("Chưa có mục nào được chọn để xóa.", "warning")
    return redirect(url_for('admin_panel', tab='issues'))


@app.route('/my-dashboard')
@login_required
def my_dashboard():
    """Trang cá nhân của User để xem lịch sử yêu cầu."""
    user_email = get_current_user_email()
        
    conn = get_db_connection()
    # Lấy booking requests
    my_bookings = conn.execute("SELECT * FROM booking_requests WHERE email = ? ORDER BY created_at DESC", (user_email,)).fetchall()
    # Lấy issue reports
    my_issues = conn.execute("SELECT * FROM issue_reports WHERE email = ? ORDER BY created_at DESC", (user_email,)).fetchall()
    # Lấy báo nghỉ
    my_cancellations = conn.execute("SELECT * FROM cancellations WHERE email = ? ORDER BY created_at DESC", (user_email,)).fetchall()
    conn.close()
    
    return render_template('my_dashboard.html', bookings=my_bookings, issues=my_issues, cancellations=my_cancellations)


# ==============================================================================
# [#QTTB-02] KÊNH THÔNG BÁO PHÒNG MÁY & BẢNG ĐỀ XUẤT PHẦN MỀM KỲ TỚI (ROOM HUB)
# ==============================================================================
VALID_HUB_ROOMS = ['ALL'] + list(ROOMS_LIST)


@app.route('/api/room-hub/state', methods=['GET'])
def api_room_hub_state():
    """API trả về toàn bộ trạng thái Bong bóng Kênh Phòng Máy (#QTTB-02):
    - Trạng thái mạng 8 phòng (đồng bộ B42Lab NetAgent)
    - Luồng thông báo vận hành & Tin ghim từng phòng
    - Cấu hình phần mềm hiện có của từng phòng
    - Danh sách đề xuất phần mềm / thư viện / cải thiện cho học kỳ tới
    """
    user_email = (get_current_user_email() or '').strip()
    user_email_lower = user_email.lower()
    user_name = get_current_user_name() or 'Giảng viên'

    conn = get_db_connection()
    try:
        admin_role = get_user_admin_role(user_email, conn=conn) if user_email else None
        is_super = (admin_role == 'super_admin')
        is_ver = is_current_user_verified(conn=conn) if user_email else False

        # 1. Trạng thái mạng 8 phòng
        net_rows = conn.execute(
            "SELECT room, status, ping_ms, updated_at FROM room_network_status"
        ).fetchall()
        net_map = {}
        for r in net_rows:
            net_map[r['room']] = {
                'status': r['status'] or 'online',
                'ping_ms': r['ping_ms'] or 0,
                'updated_at': r['updated_at'] or ''
            }

        # 2. Cấu hình & Phần mềm hiện có của từng phòng
        spec_rows = conn.execute(
            "SELECT room, spec_summary, updated_by, updated_at FROM room_software_specs"
        ).fetchall()
        specs_map = {}
        for s in spec_rows:
            specs_map[s['room']] = {
                'spec_summary': s['spec_summary'] or '',
                'updated_by': s['updated_by'] or 'Admin',
                'updated_at': format_vn_datetime(s['updated_at'], '%H:%M %d/%m/%Y') if s['updated_at'] else ''
            }

        # 3. Danh sách thông báo vận hành
        ann_rows = conn.execute('''
            SELECT id, room, category, content, is_pinned, created_by, created_at
            FROM room_announcements
            ORDER BY is_pinned DESC, id DESC
            LIMIT 250
        ''').fetchall()
        announcements = []
        latest_urgent = None
        max_ann_id = 0
        for a in ann_rows:
            aid = int(a['id'])
            if aid > max_ann_id:
                max_ann_id = aid
            item = {
                'id': aid,
                'room': a['room'],
                'category': a['category'] or 'info',
                'content': a['content'] or '',
                'is_pinned': bool(a['is_pinned']),
                'created_by': a['created_by'] or 'QTTB - Kỹ thuật phòng máy',
                'created_at_raw': a['created_at'] or '',
                'created_at_display': format_vn_datetime(a['created_at'], '%H:%M - %d/%m/%Y')
            }
            announcements.append(item)
            if item['category'] == 'urgent' and latest_urgent is None:
                latest_urgent = item

        # 4. Danh sách đề xuất phần mềm / thư viện / cải thiện
        prop_rows = conn.execute('''
            SELECT id, room, proposal_type, target_scope, title_software, description,
                   proposer_name, proposer_email, upvotes, upvoted_emails, status,
                   admin_reply, created_at, updated_at
            FROM room_software_proposals
            ORDER BY
                CASE status
                    WHEN 'planned_image' THEN 0
                    WHEN 'recorded' THEN 1
                    ELSE 2
                END,
                upvotes DESC,
                id DESC
            LIMIT 300
        ''').fetchall()
        proposals = []
        for p in prop_rows:
            try:
                up_list = json.loads(p['upvoted_emails'] or '[]')
                if not isinstance(up_list, list):
                    up_list = []
            except Exception:
                up_list = []
            up_list_lower = [str(x).strip().lower() for x in up_list if x]
            proposals.append({
                'id': int(p['id']),
                'room': p['room'],
                'proposal_type': p['proposal_type'] or 'software_next_sem',
                'target_scope': p['target_scope'] or 'next_semester',
                'title_software': p['title_software'] or '',
                'description': p['description'] or '',
                'proposer_name': p['proposer_name'] or 'Giảng viên',
                'proposer_email': p['proposer_email'] or '',
                'upvotes': max(1, len(up_list_lower) or int(p['upvotes'] or 1)),
                'has_upvoted': bool(user_email_lower and user_email_lower in up_list_lower),
                'status': p['status'] or 'recorded',
                'admin_reply': p['admin_reply'] or '',
                'created_at_display': format_vn_datetime(p['created_at'], '%H:%M - %d/%m/%Y')
            })

        # 5. Trạng thái Banner nhắc rà soát phần mềm cuối kỳ
        banner_row = conn.execute(
            "SELECT value FROM system_settings WHERE key = 'semester_survey_banner'"
        ).fetchone()
        survey_banner_enabled = bool(banner_row and str(banner_row['value']) == '1')
    finally:
        conn.close()

    return jsonify({
        'success': True,
        'max_ann_id': max_ann_id,
        'latest_urgent': latest_urgent,
        'survey_banner_enabled': survey_banner_enabled,
        'net_map': net_map,
        'specs_map': specs_map,
        'announcements': announcements,
        'proposals': proposals,
        'permissions': {
            'is_logged_in': bool(user_email),
            'can_propose': bool(user_email and is_ver),
            'can_broadcast': bool(is_super),
            'is_admin_viewer': bool(admin_role in ('super_admin', 'contributor')),
            'user_name': user_name,
            'user_email': user_email
        }
    })


@app.route('/api/room-hub/announcements', methods=['POST'])
@login_required
def api_room_hub_create_announcement():
    """Admin phát thông báo vào 1 phòng hoặc Broadcast nhiều phòng cùng lúc."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền phát thông báo vận hành.'}), 403

    data = request.get_json(silent=True) or {}
    raw_rooms = data.get('target_rooms') or []
    if isinstance(raw_rooms, str):
        raw_rooms = [raw_rooms]
    target_rooms = [str(r).strip() for r in raw_rooms if str(r).strip() in VALID_HUB_ROOMS]
    if not target_rooms:
        return jsonify({'success': False, 'message': 'Vui lòng chọn ít nhất 1 phòng nhận thông báo.'}), 400

    category = (data.get('category') or 'info').strip()
    if category not in ('urgent', 'resolved', 'info', 'maintenance'):
        category = 'info'

    content = (data.get('content') or '').strip()
    if not content:
        return jsonify({'success': False, 'message': 'Vui lòng nhập nội dung thông báo.'}), 400

    is_pinned = 1 if data.get('is_pinned') else 0
    now_iso = get_vn_now_iso()
    sender_label = 'QTTB - Kỹ thuật phòng máy'

    conn = get_db_connection()
    try:
        for room_code in target_rooms:
            if is_pinned:
                conn.execute(
                    "UPDATE room_announcements SET is_pinned = 0 WHERE room = ?",
                    (room_code,)
                )
            conn.execute('''
                INSERT INTO room_announcements (room, category, content, is_pinned, created_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (room_code, category, content, is_pinned, sender_label, now_iso))
        conn.commit()
    finally:
        conn.close()

    return jsonify({
        'success': True,
        'message': f"Đã phát thông báo tới {len(target_rooms)} kênh ({', '.join(target_rooms)}) thành công!"
    })


@app.route('/api/room-hub/announcements/<int:ann_id>/toggle-pin', methods=['POST'])
@login_required
def api_room_hub_toggle_pin(ann_id):
    """Admin Ghim hoặc Bỏ ghim 1 thông báo đầu phòng."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền ghim thông báo.'}), 403

    conn = get_db_connection()
    try:
        row = conn.execute("SELECT id, room, is_pinned FROM room_announcements WHERE id = ?", (ann_id,)).fetchone()
        if not row:
            return jsonify({'success': False, 'message': 'Không tìm thấy thông báo.'}), 404
        new_pin = 0 if row['is_pinned'] else 1
        if new_pin == 1:
            conn.execute("UPDATE room_announcements SET is_pinned = 0 WHERE room = ?", (row['room'],))
        conn.execute("UPDATE room_announcements SET is_pinned = ? WHERE id = ?", (new_pin, ann_id))
        conn.commit()
    finally:
        conn.close()

    return jsonify({
        'success': True,
        'is_pinned': bool(new_pin),
        'message': 'Đã ghim thông báo lên đầu phòng!' if new_pin else 'Đã bỏ ghim thông báo.'
    })


@app.route('/api/room-hub/announcements/<int:ann_id>', methods=['DELETE'])
@login_required
def api_room_hub_delete_announcement(ann_id):
    """Admin xóa 1 thông báo."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền xóa thông báo.'}), 403

    conn = get_db_connection()
    try:
        conn.execute("DELETE FROM room_announcements WHERE id = ?", (ann_id,))
        conn.commit()
    finally:
        conn.close()

    return jsonify({'success': True, 'message': 'Đã xóa thông báo.'})


@app.route('/api/room-hub/semester-reset', methods=['POST'])
@login_required
def api_room_hub_semester_reset():
    """Admin làm mới lịch sử thông báo học kỳ cũ (giữ lại cấu hình phần mềm & các đề xuất kỳ tới chưa hoàn tất)."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền làm mới học kỳ.'}), 403

    data = request.get_json(silent=True) or {}
    clear_completed_proposals = bool(data.get('clear_completed_proposals', True))
    now_iso = get_vn_now_iso()

    conn = get_db_connection()
    try:
        conn.execute("DELETE FROM room_announcements")
        if clear_completed_proposals:
            conn.execute("DELETE FROM room_software_proposals WHERE status = 'completed'")
        conn.execute('''
            INSERT INTO room_announcements (room, category, content, is_pinned, created_by, created_at)
            VALUES ('ALL', 'info', 'Đã làm mới Kênh thông báo cho Học kỳ mới. Quý Thầy/Cô có thể theo dõi tình trạng vận hành hoặc gửi đề xuất phần mềm tại từng phòng.', 1, 'QTTB - Kỹ thuật phòng máy', ?)
        ''', (now_iso,))
        conn.commit()
    finally:
        conn.close()

    return jsonify({
        'success': True,
        'message': 'Đã làm mới lịch sử thông báo cho Học kỳ mới thành công!'
    })


@app.route('/api/room-hub/specs', methods=['POST'])
@login_required
def api_room_hub_update_specs():
    """Admin cập nhật danh sách phần mềm & cấu hình hiện có của phòng máy."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền cập nhật cấu hình phần mềm.'}), 403

    data = request.get_json(silent=True) or {}
    room = (data.get('room') or '').strip()
    spec_summary = (data.get('spec_summary') or '').strip()
    if room not in VALID_HUB_ROOMS or not spec_summary:
        return jsonify({'success': False, 'message': 'Thông tin phòng hoặc cấu hình phần mềm không hợp lệ.'}), 400

    now_iso = get_vn_now_iso()
    conn = get_db_connection()
    try:
        conn.execute('''
            INSERT INTO room_software_specs (room, spec_summary, updated_by, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(room) DO UPDATE SET
                spec_summary = excluded.spec_summary,
                updated_by = excluded.updated_by,
                updated_at = excluded.updated_at
        ''', (room, spec_summary, get_current_user_name() or 'Admin', now_iso))
        conn.commit()
    finally:
        conn.close()

    return jsonify({'success': True, 'message': f'Đã cập nhật danh sách phần mềm hiện có cho kênh {room}!'})


@app.route('/api/room-hub/toggle-survey-banner', methods=['POST'])
@login_required
def api_room_hub_toggle_survey_banner():
    """Admin bật/tắt Banner nhắc Giảng viên rà soát phần mềm cho Học kỳ mới."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền thực hiện.'}), 403

    conn = get_db_connection()
    try:
        row = conn.execute("SELECT value FROM system_settings WHERE key = 'semester_survey_banner'").fetchone()
        current_val = str(row['value']) if row else '0'
        new_val = '0' if current_val == '1' else '1'
        conn.execute(
            "INSERT OR REPLACE INTO system_settings (key, value) VALUES ('semester_survey_banner', ?)",
            (new_val,)
        )
        conn.commit()
    finally:
        conn.close()

    return jsonify({
        'success': True,
        'survey_banner_enabled': (new_val == '1'),
        'message': 'Đã BẬT đợt nhắc Giảng viên đề xuất phần mềm cho Học kỳ mới!' if new_val == '1' else 'Đã TẮT thông báo nhắc rà soát phần mềm cuối kỳ.'
    })


@app.route('/api/room-hub/proposals', methods=['POST'])
@login_required
def api_room_hub_create_proposal():
    """Giảng viên (đã xác thực) hoặc Admin gửi đề xuất Phần mềm / Thư viện / Cải thiện cho 1 hoặc nhiều phòng."""
    user_email = (get_current_user_email() or '').strip()
    user_name = (get_current_user_name() or 'Giảng viên').strip()
    is_admin = (get_user_admin_role(user_email) in ('super_admin', 'contributor'))

    if not is_admin:
        allowed, retry_after = check_submission_rate_limit(user_email)
        if not allowed:
            return jsonify({
                'success': False,
                'message': f'Mỗi tài khoản chỉ gửi tối đa 2 đề xuất trong 1 phút. Vui lòng đợi {retry_after} giây.'
            }), 429

    data = request.get_json(silent=True) or {}
    raw_rooms = data.get('rooms') or data.get('room') or []
    if isinstance(raw_rooms, str):
        raw_rooms = [raw_rooms]
    target_rooms = [str(r).strip() for r in raw_rooms if str(r).strip() in VALID_HUB_ROOMS]
    if not target_rooms:
        return jsonify({'success': False, 'message': 'Vui lòng chọn ít nhất 1 phòng máy cần đề xuất.'}), 400

    proposal_type = (data.get('proposal_type') or 'software_next_sem').strip()
    if proposal_type not in ('software_next_sem', 'library_update', 'hardware_improve'):
        proposal_type = 'software_next_sem'

    target_scope = (data.get('target_scope') or 'next_semester').strip()
    if target_scope not in ('current_semester', 'next_semester'):
        target_scope = 'next_semester'

    title_software = (data.get('title_software') or '').strip()
    description = (data.get('description') or '').strip()
    if not title_software:
        return jsonify({'success': False, 'message': 'Vui lòng nhập tên phần mềm, thư viện hoặc nội dung cần cải thiện.'}), 400

    now_iso = get_vn_now_iso()
    initial_voters = json.dumps([user_email.lower()])

    conn = get_db_connection()
    try:
        for room_code in target_rooms:
            conn.execute('''
                INSERT INTO room_software_proposals (
                    room, proposal_type, target_scope, title_software, description,
                    proposer_name, proposer_email, upvotes, upvoted_emails, status,
                    admin_reply, created_at, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?, 'recorded', '', ?, ?)
            ''', (
                room_code, proposal_type, target_scope, title_software, description,
                user_name, user_email, initial_voters, now_iso, now_iso
            ))
        if not is_admin:
            record_submission_rate_log(user_email, action_type='software_proposal', conn=conn)
        conn.commit()
    finally:
        conn.close()

    return jsonify({
        'success': True,
        'message': f"Đã ghi nhận đề xuất vào {', '.join(target_rooms)}! Các giảng viên khác dạy cùng phòng có thể xem và bấm đồng tình (+1)."
    })


@app.route('/api/room-hub/proposals/<int:prop_id>/upvote', methods=['POST'])
@login_required
def api_room_hub_upvote_proposal(prop_id):
    """Giảng viên bấm '👍 Tôi cũng cần (+1)' trên một đề xuất đã có của phòng."""
    user_email = (get_current_user_email() or '').strip().lower()
    if not user_email:
        return jsonify({'success': False, 'message': 'Vui lòng đăng nhập để bấm đồng tình.'}), 401

    conn = get_db_connection()
    try:
        row = conn.execute(
            "SELECT id, upvotes, upvoted_emails FROM room_software_proposals WHERE id = ?",
            (prop_id,)
        ).fetchone()
        if not row:
            return jsonify({'success': False, 'message': 'Không tìm thấy đề xuất này.'}), 404

        try:
            voters = json.loads(row['upvoted_emails'] or '[]')
            if not isinstance(voters, list):
                voters = []
        except Exception:
            voters = []
        voters = [str(v).strip().lower() for v in voters if v]

        if user_email in voters:
            if len(voters) > 1:
                voters.remove(user_email)
                action_msg = 'Đã bỏ đánh dấu (+1).'
            else:
                action_msg = 'Bạn là người khởi tạo đề xuất này.'
        else:
            voters.append(user_email)
            action_msg = 'Đã cộng (+1) nhu cầu sử dụng cho đề xuất này!'

        new_count = max(1, len(voters))
        conn.execute(
            "UPDATE room_software_proposals SET upvotes = ?, upvoted_emails = ? WHERE id = ?",
            (new_count, json.dumps(voters), prop_id)
        )
        conn.commit()
    finally:
        conn.close()

    return jsonify({'success': True, 'upvotes': new_count, 'message': action_msg})


@app.route('/api/room-hub/proposals/<int:prop_id>/admin-update', methods=['POST'])
@login_required
def api_room_hub_admin_update_proposal(prop_id):
    """Admin cập nhật trạng thái ('recorded', 'planned_image', 'completed'), ghi chú phản hồi hoặc xóa đề xuất."""
    if get_user_admin_role() != 'super_admin':
        return jsonify({'success': False, 'message': 'Chỉ Super Admin mới có quyền cập nhật trạng thái đề xuất.'}), 403

    data = request.get_json(silent=True) or {}
    action = (data.get('action') or 'update').strip()

    conn = get_db_connection()
    try:
        if action == 'delete':
            conn.execute("DELETE FROM room_software_proposals WHERE id = ?", (prop_id,))
            conn.commit()
            return jsonify({'success': True, 'message': 'Đã xóa đề xuất phần mềm.'})

        status = (data.get('status') or 'recorded').strip()
        if status not in ('recorded', 'planned_image', 'completed'):
            status = 'recorded'
        admin_reply = (data.get('admin_reply') or '').strip()
        now_iso = get_vn_now_iso()

        conn.execute('''
            UPDATE room_software_proposals
            SET status = ?, admin_reply = ?, updated_at = ?
            WHERE id = ?
        ''', (status, admin_reply, now_iso, prop_id))
        conn.commit()
    finally:
        conn.close()

    return jsonify({'success': True, 'message': 'Đã cập nhật trạng thái & phản hồi cho đề xuất!'})


_AUTO_POLLER_STARTED = False
_AUTO_POLLER_LOCK = threading.Lock()


def _run_scheduled_router_poll_once():
    """Thực hiện 1 chu kỳ quét tự động 8 Router trong khung giờ 4 Ca học (Thứ 2 – Thứ 7)."""
    from usage_report_generator import detect_current_ca_slot
    now_dt = get_vn_now()
    if now_dt.weekday() >= 6:  # Bỏ qua Chủ Nhật
        return

    conn = get_db_connection()
    try:
        ca_cfg = get_ca_time_config(conn)
        ca_slot, _, _ = detect_current_ca_slot(now_dt, ca_cfg)
        if ca_slot not in (1, 2, 3, 4):
            return

        cfg_rows = conn.execute(
            "SELECT key, value FROM system_settings WHERE key IN ('router_admin_user', 'router_admin_pass', 'airpro_admin_user', 'airpro_admin_pass', 'pc_mac_ouis')"
        ).fetchall()
        cfg_map = {r['key']: (r['value'] or '') for r in cfg_rows}
        r_user = cfg_map.get('router_admin_user') or 'admin'
        r_pass = decrypt_router_secret(cfg_map.get('router_admin_pass') or '')
        a_user = cfg_map.get('airpro_admin_user') or 'admin'
        a_pass = decrypt_router_secret(cfg_map.get('airpro_admin_pass') or '')
        pc_mac_ouis = cfg_map.get('pc_mac_ouis') or '4C:D7:17,00:68:EB,80:E8:2C'

        rows = conn.execute("SELECT * FROM room_network_status").fetchall()
        room_configs = [dict(r) for r in rows]
        if not room_configs:
            return

        poll_results = poll_all_routers_concurrently(
            room_configs,
            username=r_user,
            password=r_pass,
            airpro_user=a_user,
            airpro_pass=a_pass,
            pc_mac_ouis=pc_mac_ouis
        )
        for _, res in poll_results.items():
            _persist_router_poll_result(conn, res)
        conn.commit()
    except Exception as ex:
        print(f"[Router Auto-Poll Error] {ex}")
    finally:
        conn.close()


def _start_router_auto_poller(interval_sec=600):
    """Khởi chạy luồng nền tự động quét 8 Router mỗi 10 phút trong khung giờ 4 Ca học (chỉ chạy ở môi trường nội bộ)."""
    global _AUTO_POLLER_STARTED
    if is_cloud_hosted_env():
        return
    with _AUTO_POLLER_LOCK:
        if _AUTO_POLLER_STARTED:
            return
        _AUTO_POLLER_STARTED = True

    def _loop():
        time.sleep(20)
        while True:
            try:
                _run_scheduled_router_poll_once()
            except Exception as ex:
                print(f"[Router Auto-Poll Loop Error] {ex}")
            time.sleep(interval_sec)

    t = threading.Thread(target=_loop, name='router-auto-poller', daemon=True)
    t.start()


if __name__ == '__main__':
    import sys
    is_pythonw = sys.executable.lower().endswith('pythonw.exe') or sys.stdout is None
    if is_pythonw:
        sys.stdout = open(os.devnull, 'w', encoding='utf-8')
        sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    debug_mode = os.environ.get('FLASK_DEBUG', 'False').lower() == 'true'
    if not debug_mode or os.environ.get('WERKZEUG_RUN_MAIN') == 'true':
        _start_router_auto_poller(interval_sec=600)
    app.run(debug=debug_mode, use_reloader=(debug_mode and not is_pythonw), host='127.0.0.1', port=5000)
