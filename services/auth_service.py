"""Phân hệ xác thực, phân quyền quản trị, cấu hình Local Admin và kiểm soát tần suất gửi đơn."""

import re
import time
import threading
import urllib.parse
from functools import wraps
from flask import session, request, redirect, url_for, flash, jsonify
from database import get_db_connection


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

LOCAL_ADMIN_MAX_ATTEMPTS = 5
LOCAL_ADMIN_LOCKOUT_SECONDS = 300
_LOCAL_ADMIN_FAILED_ATTEMPTS = {}
_LOCAL_ADMIN_LOCK = threading.Lock()
_RESERVED_LOCAL_PATHS = {
    'login', 'logout', 'admin', 'api', 'static', 'auth',
    'trang-chu', 'dang-ky-muon-phong', 'bao-cao-su-co', 'thong-bao-nghi',
    'lien-he', 'lich-su-cua-toi', 'xac-minh-giang-vien', 'booking',
    'submit_issue', 'submit_bulk_booking', 'check_conflict', 'submit-cancellation'
}


def sanitize_local_admin_path(raw_path):
    """Chuẩn hóa đường dẫn đăng nhập Admin cục bộ (chỉ chữ thường, số, gạch ngang, gạch dưới)."""
    slug = (raw_path or '').strip().strip('/').lower()
    slug = re.sub(r'[^a-z0-9_-]', '', slug)
    return slug


def get_local_admin_config(conn=None, include_hash=False):
    """Lấy cấu hình đăng nhập Admin cục bộ từ bảng system_settings."""
    close_after = False
    if conn is None:
        conn = get_db_connection()
        close_after = True
    try:
        rows = conn.execute(
            "SELECT key, value FROM system_settings WHERE key IN ("
            "'local_admin_enabled', 'local_admin_username', 'local_admin_password_hash', "
            "'local_admin_display_name', 'local_admin_path', 'local_admin_updated_at')"
        ).fetchall()
    except Exception:
        rows = []
    if close_after:
        conn.close()

    data = {str(r['key']).strip(): (str(r['value']) if r['value'] is not None else '') for r in rows}
    pw_hash = (data.get('local_admin_password_hash') or '').strip()
    login_path = sanitize_local_admin_path(data.get('local_admin_path') or 'admin-login')
    if not login_path or login_path in _RESERVED_LOCAL_PATHS:
        login_path = 'admin-login'
    cfg = {
        'enabled': (data.get('local_admin_enabled', '1').strip() != '0'),
        'username': (data.get('local_admin_username') or 'admin').strip() or 'admin',
        'display_name': (data.get('local_admin_display_name') or 'Quản trị viên Cục bộ').strip() or 'Quản trị viên Cục bộ',
        'login_path': login_path,
        'has_password': bool(pw_hash),
        'updated_at': (data.get('local_admin_updated_at') or '').strip(),
    }
    if include_hash:
        cfg['password_hash'] = pw_hash
    return cfg


def is_safe_redirect_url(target):
    """Kiểm tra URL chuyển hướng có an toàn (cùng origin hoặc đường dẫn nội bộ) để tránh Open Redirect."""
    if not target:
        return False
    ref_url = urllib.parse.urlparse(request.host_url)
    test_url = urllib.parse.urlparse(urllib.parse.urljoin(request.host_url, target))
    return test_url.scheme in ('http', 'https') and ref_url.netloc == test_url.netloc


def _check_local_admin_rate_limit(client_ip):
    """Kiểm tra giới hạn số lần đăng nhập cục bộ sai liên tiếp theo IP."""
    now_ts = time.time()
    cutoff = now_ts - LOCAL_ADMIN_LOCKOUT_SECONDS
    with _LOCAL_ADMIN_LOCK:
        attempts = [ts for ts in _LOCAL_ADMIN_FAILED_ATTEMPTS.get(client_ip, []) if ts >= cutoff]
        if attempts:
            _LOCAL_ADMIN_FAILED_ATTEMPTS[client_ip] = attempts
        else:
            _LOCAL_ADMIN_FAILED_ATTEMPTS.pop(client_ip, None)
        if len(attempts) >= LOCAL_ADMIN_MAX_ATTEMPTS:
            retry_after = max(1, int(round((attempts[0] + LOCAL_ADMIN_LOCKOUT_SECONDS) - now_ts)))
            return False, retry_after
    return True, 0


def _record_local_admin_failure(client_ip):
    now_ts = time.time()
    cutoff = now_ts - LOCAL_ADMIN_LOCKOUT_SECONDS
    with _LOCAL_ADMIN_LOCK:
        attempts = [ts for ts in _LOCAL_ADMIN_FAILED_ATTEMPTS.get(client_ip, []) if ts >= cutoff]
        attempts.append(now_ts)
        _LOCAL_ADMIN_FAILED_ATTEMPTS[client_ip] = attempts


def _clear_local_admin_failures(client_ip):
    with _LOCAL_ADMIN_LOCK:
        _LOCAL_ADMIN_FAILED_ATTEMPTS.pop(client_ip, None)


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
            flash(f"{msg}", "warning")
            return redirect(request.referrer or url_for('admin_panel'))

        return f(*args, **kwargs)
    return decorated_function

