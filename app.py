from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, send_file, Response, abort
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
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
    get_vn_now,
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
    get_live_room_session_summary,
    build_usage_excel_report
)
from grandstream_router_monitor import (
    poll_all_routers_concurrently,
    reboot_grandstream_router,
    format_rate_human,
    format_bytes_human,
    DEFAULT_ROOM_MODELS,
    DEFAULT_LAN_SUBNETS
)
import pandas as pd
import urllib.request
import urllib.parse
import threading
import datetime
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
from services.auth_service import (
    SUPER_ADMIN_EMAIL,
    ADMIN_EMAILS,
    ALLOWED_EMAIL_DOMAINS,
    DEFAULT_TEACHER_PASSCODE,
    RATE_LIMIT_MAX_REQUESTS,
    RATE_LIMIT_WINDOW_SECONDS,
    LOCAL_ADMIN_MAX_ATTEMPTS,
    LOCAL_ADMIN_LOCKOUT_SECONDS,
    _RESERVED_LOCAL_PATHS,
    get_current_user_email,
    get_current_user_name,
    get_admin_permissions_list,
    get_user_admin_role,
    get_all_admin_emails,
    sanitize_local_admin_path,
    get_local_admin_config,
    is_safe_redirect_url,
    _check_local_admin_rate_limit,
    _record_local_admin_failure,
    _clear_local_admin_failures,
    is_user_blocked,
    check_submission_rate_limit,
    record_submission_rate_log,
    get_teacher_passcode,
    get_booking_status_config,
    is_current_user_verified,
    login_required,
    admin_required,
)
from services.email_service import (
    get_email_settings,
    send_smtp_email_sync,
    build_request_notification_email,
    notify_user_on_status_change,
    build_admin_alert_email,
    notify_admin_on_new_request,
)
from services.schedule_service import (
    normalize_study_period_str,
    normalize_room_code,
    parse_cancellation_period_range,
    find_approved_cancellation_for_schedule,
    extract_exam_time_range,
    enrich_schedule_row,
    get_detailed_free_slots_data,
    is_pending_request_active_on_date,
    check_room_slot_availability,
)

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
# PHÂN HỆ XÁC THỰC GOOGLE OAUTH 2.0
# ==========================================

@app.route('/login')
def login_page():
    next_url = request.args.get('next') or url_for('home_page')
    if not is_safe_redirect_url(next_url):
        next_url = url_for('home_page')
    if get_current_user_email():
        return redirect(next_url)
    oauth_configured = bool(GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET)
    return render_template(
        'login.html',
        next_url=next_url,
        oauth_configured=oauth_configured
    )


def _handle_local_admin_login_post(local_cfg, next_url, login_route_url):
    """Xử lý POST đăng nhập Admin cục bộ dùng chung cho URL ẩn."""
    if not local_cfg['enabled'] or not local_cfg['has_password']:
        abort(404)

    client_ip = (request.remote_addr or 'unknown').strip()
    allowed, retry_after = _check_local_admin_rate_limit(client_ip)
    if not allowed:
        flash(f"Bạn đã nhập sai quá {LOCAL_ADMIN_MAX_ATTEMPTS} lần. Vui lòng thử lại sau {retry_after} giây.", "danger")
        return redirect(login_route_url)

    username = (request.form.get('username') or '').strip()
    password = request.form.get('password') or ''

    if not username or not password:
        flash("Vui lòng nhập đầy đủ Tên đăng nhập và Mật khẩu quản trị cục bộ.", "warning")
        return redirect(login_route_url)

    if (
        username.lower() == local_cfg['username'].lower()
        and check_password_hash(local_cfg['password_hash'], password)
    ):
        _clear_local_admin_failures(client_ip)
        session['user_email'] = SUPER_ADMIN_EMAIL
        session['user_name'] = local_cfg['display_name'] or local_cfg['username']
        session['is_verified'] = True
        session['auth_method'] = 'local_admin'
        flash(f"Đăng nhập quản trị cục bộ thành công! Xin chào {session['user_name']}.", "success")
        return redirect(next_url)

    _record_local_admin_failure(client_ip)
    flash("Tên đăng nhập hoặc mật khẩu Admin cục bộ không chính xác.", "danger")
    return redirect(login_route_url)


@app.route('/<local_slug>', methods=['GET', 'POST'])
def local_admin_portal(local_slug):
    """Trang đăng nhập Admin cục bộ tại đường dẫn ẩn riêng (mặc định: /admin-login)."""
    local_cfg = get_local_admin_config(include_hash=True)
    if (local_slug or '').strip().lower() != local_cfg['login_path'].lower():
        abort(404)

    if not local_cfg['enabled'] or not local_cfg['has_password']:
        abort(404)

    next_url = (request.args.get('next') or request.form.get('next') or '').strip()
    if not is_safe_redirect_url(next_url):
        next_url = url_for('admin_panel')

    if request.method == 'POST':
        retry_url = url_for('local_admin_portal', local_slug=local_cfg['login_path'], next=next_url)
        return _handle_local_admin_login_post(local_cfg, next_url, retry_url)

    if get_current_user_email():
        return redirect(next_url)

    return render_template(
        'local_admin_login.html',
        next_url=next_url,
        local_admin_path=local_cfg['login_path']
    )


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
        flash(f"Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.", "danger")
        return redirect(url_for('report_page'))

    reporter_name = (request.form.get('reporter_name') or get_current_user_name() or '').strip()
    department = (request.form.get('department') or '').strip()
    room = (request.form.get('room') or '').strip()
    machine_number = (request.form.get('machine_number') or '').strip()
    issue_category = (request.form.get('issue_category') or '').strip()
    description = (request.form.get('description') or '').strip()

    if not department or not description:
        flash("Vui lòng chọn Đơn vị và nhập Mô tả chi tiết yêu cầu (bắt buộc) trước khi gửi!", "danger")
        return redirect(url_for('report_page', room=room))

    if 'công tác thi' in issue_category.lower() or 'ngắt/mở internet' in issue_category.lower():
        net_date_raw = (request.form.get('net_action_date') or '').strip()
        net_off = (request.form.get('net_off_time') or '').strip()
        net_on = (request.form.get('net_on_time') or '').strip()
        if not net_date_raw or not net_off or not net_on:
            flash("Vui lòng chọn đầy đủ Ngày và khung giờ (Từ - Đến) cho yêu cầu hỗ trợ công tác thi!", "danger")
            return redirect(url_for('report_page', room=room))
        if net_on <= net_off:
            flash("Giờ kết thúc (Đến) phải lớn hơn giờ bắt đầu (Từ)!", "danger")
            return redirect(url_for('report_page', room=room))
        dt_parsed = parse_study_period_date(net_date_raw)
        date_disp = dt_parsed.strftime('%d/%m/%Y') if dt_parsed else net_date_raw
        wd_lbl = get_vn_weekday_label(net_date_raw)
        wd_suffix = f" ({wd_lbl})" if wd_lbl else ""
        schedule_header = f"[Lịch Ngắt/Mở Internet] Ngày {date_disp}{wd_suffix} • Từ: {net_off} — Đến: {net_on}"
        description = f"{schedule_header}\n{description}"
    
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
        flash(f"Gửi yêu cầu hỗ trợ kỹ thuật thành công! Bộ phận QTTB đã tiếp nhận và sẽ nhanh chóng xử lý.{email_suffix}", "request_success")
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

@app.route('/booking', methods=['POST'])
@login_required
def submit_booking():
    """Xử lý data khi User gửi form mượn phòng (có kiểm tra xung đột phòng 2 lớp)."""
    user_email = get_current_user_email()
    cfg = get_booking_status_config()
    is_admin = (get_user_admin_role(user_email) in ('super_admin', 'contributor'))
    if not cfg['enabled'] and not is_admin:
        flash(f"Cổng đăng ký mượn phòng hiện đang tạm khóa: {cfg['notice']}", "danger")
        return redirect(url_for('booking_page'))

    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        flash(f"Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.", "danger")
        return redirect(url_for('booking_page'))

    requester_name = request.form.get('requester_name') or get_current_user_name()
    room = (request.form.get('room') or 'Any').strip()
    day_of_week = int(request.form.get('day_of_week')) if request.form.get('day_of_week') else None
    start_period = float(request.form.get('start_period')) if request.form.get('start_period') else None
    end_period = float(request.form.get('end_period')) if request.form.get('end_period') else None
    purpose = (request.form.get('purpose') or '').strip()
    purpose_other = (request.form.get('purpose_other') or '').strip()
    exam_start_time = (request.form.get('exam_start_time') or '').strip()
    exam_end_time = (request.form.get('exam_end_time') or '').strip()
    if purpose == 'Khác' and purpose_other:
        purpose = f"Khác: {purpose_other}"
    elif purpose == 'Tổ chức thi' and exam_start_time and exam_end_time:
        purpose = f"Tổ chức thi ({exam_start_time} - {exam_end_time})"
    internet_requirement = (request.form.get('internet_requirement') or '').strip()
    if 'thi' not in purpose.lower():
        internet_requirement = ''
    subject_code = request.form.get('subject_code')
    class_code = request.form.get('class_code')
    subject_name = request.form.get('subject_name')
    department = request.form.get('department')
    raw_study_period = (request.form.get('study_period') or request.form.get('study_date') or '').strip()
    study_period = normalize_study_period_str(raw_study_period) if raw_study_period else ''
    software_required = request.form.get('software_required')
    
    # Validate tiết bắt đầu và kết thúc
    if start_period is None or end_period is None or day_of_week is None:
        flash("Vui lòng chọn đầy đủ Thứ, Tiết bắt đầu và Tiết kết thúc!", "danger")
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
        INSERT INTO booking_requests (
            requester_name, room, day_of_week, start_period, end_period, purpose,
            subject_code, class_code, subject_name, department, study_period, software_required,
            status, email, created_at, request_type, internet_requirement
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Processing', ?, ?, 'room', ?)
    ''', (
        requester_name, room, day_of_week, start_period, end_period, purpose,
        subject_code, class_code, subject_name, department, study_period, software_required,
        user_email, get_vn_now_iso(), internet_requirement
    ))
    record_submission_rate_log(user_email, action_type='booking', conn=conn)
    conn.commit()
    booking_payload = {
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
        'request_type': 'room',
        'internet_requirement': internet_requirement,
        'email': user_email
    }
    email_suffix = notify_user_on_status_change('booking', booking_payload, 'Processing', conn=conn)
    notify_admin_on_new_request('booking', booking_payload, conn=conn)
    conn.close()
    
    flash(f"Gửi yêu cầu đăng ký phòng thành công! Hệ thống đã tiếp nhận yêu cầu.{email_suffix}", "request_success")
    return redirect(url_for('booking_page'))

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
            'message': f"Cổng đăng ký mượn phòng hiện đang tạm khóa: {cfg['notice']}"
        }), 403

    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        return jsonify({
            'success': False,
            'rate_limited': True,
            'message': f'Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.'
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
            item_purpose = (item.get('purpose') or '').strip()
            item_inet = (item.get('internet_requirement') or '').strip() if 'thi' in item_purpose.lower() else ''
            raw_sp = (item.get('study_period') or item.get('study_date') or '').strip()
            norm_sp = normalize_study_period_str(raw_sp) if raw_sp else ''
            item['study_period'] = norm_sp
            item['internet_requirement'] = item_inet
            conn.execute('''
                INSERT INTO booking_requests (
                    requester_name, room, day_of_week, start_period, end_period, purpose, 
                    subject_code, class_code, subject_name, department, study_period, software_required, 
                    status, email, created_at, request_type, internet_requirement
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Processing', ?, ?, 'room', ?)
            ''', (
                req_name, 
                item.get('room'), 
                int(item.get('day_of_week')),
                float(item.get('start_period')), 
                float(item.get('end_period')), 
                item_purpose, 
                item.get('subject_code'), 
                item.get('class_code'), 
                item.get('subject_name'), 
                item.get('department'), 
                norm_sp, 
                item.get('software_required'),
                user_email,
                get_vn_now_iso(),
                item_inet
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
            'message': 'Vui lòng chọn đầy đủ Thứ, Tiết bắt đầu và Tiết kết thúc hợp lệ!'
        })

    raw_req_date = data.get('study_period') or data.get('study_date') or ''
    req_ref_date = parse_study_period_date(raw_req_date) or get_vn_today()

    conn = get_db_connection()
    avail = check_room_slot_availability(conn, room, dow, req_start, req_end, ref_date=req_ref_date)
    conn.close()
    return jsonify(avail)

@app.route('/api/room-schedules-by-date')
@login_required
def api_room_schedules_by_date():
    """API trả về danh sách TKB đang hoạt động của một phòng vào đúng ngày/thứ được chọn (dùng cho trang Báo vắng / Kết thúc môn)."""
    room = (request.args.get('room') or '').strip()
    raw_date = (request.args.get('date') or '').strip()
    target_date = parse_study_period_date(raw_date) if raw_date else None
    if target_date is None:
        target_date = get_vn_today()

    wd = target_date.weekday()  # 0=Mon..6=Sun
    weekday_label = 'Chủ Nhật' if wd == 6 else f'Thứ {wd + 2}'
    dow = 8 if wd == 6 else (wd + 2)

    if not room or dow == 8:
        return jsonify({
            'room': room,
            'date': target_date.strftime('%d/%m/%Y'),
            'date_iso': target_date.strftime('%Y-%m-%d'),
            'weekday_label': weekday_label,
            'day_of_week': dow,
            'schedules': []
        })

    conn = get_db_connection()
    rows = conn.execute(
        'SELECT * FROM schedules WHERE room = ? AND day_of_week = ? AND COALESCE(is_ended_early, 0) = 0 ORDER BY start_period ASC',
        (room, dow)
    ).fetchall()
    approved_cancellations = conn.execute(
        "SELECT * FROM cancellations WHERE status = 'Approved'"
    ).fetchall()
    conn.close()

    def _fmt_num(val):
        try:
            f = float(val)
            return str(int(f)) if f.is_integer() else str(f)
        except Exception:
            return str(val)

    items = []
    for row in rows:
        enriched = enrich_schedule_row(row, ref_date=target_date)
        if not enriched['door_open']:
            continue
        sp = row['start_period']
        ep = row['end_period']
        period_label = f"Tiết {_fmt_num(sp)} - {_fmt_num(ep)}"
        ca_slots = get_schedule_ca_slots(sp, ep)
        if len(ca_slots) == 1:
            ca_label = f"Ca {ca_slots[0]}"
        elif len(ca_slots) > 1:
            ca_label = f"Ca {ca_slots[0]} - {ca_slots[-1]}"
        else:
            ca_label = ""

        already_cancelled = bool(
            find_approved_cancellation_for_schedule(row, {target_date}, approved_cancellations)
        )
        dept_clean = (row['department'] or '').strip()

        items.append({
            'id': row['id'],
            'subject_name': (row['subject_name'] or '').strip(),
            'class_code': (row['class_code'] or '').strip(),
            'department': dept_clean,
            'start_period': sp,
            'end_period': ep,
            'period_label': period_label,
            'ca_label': ca_label,
            'schedule_type': (row['schedule_type'] or 'study') if 'schedule_type' in row.keys() else 'study',
            'already_cancelled': already_cancelled
        })

    return jsonify({
        'room': room,
        'date': target_date.strftime('%d/%m/%Y'),
        'date_iso': target_date.strftime('%Y-%m-%d'),
        'weekday_label': weekday_label,
        'day_of_week': dow,
        'schedules': items
    })


@app.route('/thong-bao-nghi')
@login_required
def cancellation_page():
    """Hiển thị trang thông báo nghỉ gấp / kết thúc môn học."""
    return render_template('cancellation.html')

@app.route('/submit-cancellation', methods=['POST'])
@login_required
def submit_cancellation():
    """Xử lý data khi giáo viên báo nghỉ gấp."""
    user_email = get_current_user_email()
    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        flash(f"Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 đơn trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa trước khi gửi tiếp.", "danger")
        return redirect(url_for('cancellation_page'))

    teacher_name = (request.form.get('teacher_name') or get_current_user_name() or '').strip()
    department = (request.form.get('department') or '').strip()
    room = (request.form.get('room') or '').strip()
    cancel_date = (request.form.get('cancel_date') or '').strip()
    period = (request.form.get('period') or '').strip()
    reason = (request.form.get('reason') or '').strip()

    if not department or not cancel_date or not room or not period:
        flash("Vui lòng điền đầy đủ Ngày vắng, Phòng, Ca/Tiết và Khoa / Đơn vị!", "danger")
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


@app.route('/submit-bulk-cancellation', methods=['POST'])
@login_required
def submit_bulk_cancellation():
    """Xử lý gửi hàng loạt nhiều môn/ca báo vắng hoặc kết thúc môn từ hàng đợi."""
    user_email = get_current_user_email()
    allowed, retry_after = check_submission_rate_limit(user_email)
    if not allowed:
        return jsonify({
            'success': False,
            'rate_limited': True,
            'message': f'Giới hạn tốc độ gửi: Mỗi tài khoản chỉ được gửi tối đa 2 lần trong vòng 1 phút để chống spam. Vui lòng đợi {retry_after} giây nữa.'
        }), 429

    items = request.get_json(silent=True)
    if not items or not isinstance(items, list):
        return jsonify({'success': False, 'message': 'Danh sách hàng đợi trống hoặc không hợp lệ.'}), 400

    default_name = get_current_user_name() or ''
    cleaned_items = []
    for idx, it in enumerate(items, start=1):
        if not isinstance(it, dict):
            return jsonify({'success': False, 'message': f'Mục số {idx} không hợp lệ.'}), 400
        teacher_name = (it.get('teacher_name') or default_name).strip()
        department = (it.get('department') or '').strip()
        room = (it.get('room') or '').strip()
        cancel_date = (it.get('cancel_date') or '').strip()
        period = (it.get('period') or '').strip()
        reason = (it.get('reason') or '').strip()
        if not department or not cancel_date or not room or not period:
            return jsonify({
                'success': False,
                'message': f'Mục số {idx} thiếu thông tin bắt buộc (Ngày, Phòng, Ca/Tiết hoặc Khoa/Đơn vị).'
            }), 400
        cleaned_items.append({
            'teacher_name': teacher_name,
            'department': department,
            'room': room,
            'cancel_date': cancel_date,
            'period': period,
            'reason': reason,
            'email': user_email
        })

    conn = get_db_connection()
    email_suffix = ""
    try:
        now_iso = get_vn_now_iso()
        for rec in cleaned_items:
            conn.execute('''
                INSERT INTO cancellations (teacher_name, department, room, cancel_date, period, reason, status, email, created_at)
                VALUES (?, ?, ?, ?, ?, ?, 'Processing', ?, ?)
            ''', (
                rec['teacher_name'], rec['department'], rec['room'],
                rec['cancel_date'], rec['period'], rec['reason'],
                user_email, now_iso
            ))
        record_submission_rate_log(user_email, action_type='bulk_cancellation', conn=conn)
        conn.commit()
        for rec in cleaned_items:
            email_suffix = notify_user_on_status_change('cancellation', rec, 'Processing', conn=conn)
            notify_admin_on_new_request('cancellation', rec, conn=conn)
    except Exception as e:
        conn.rollback()
        conn.close()
        return jsonify({'success': False, 'message': f'Lỗi lưu danh sách báo vắng: {e}'}), 500
    conn.close()

    flash(
        f"Đã gửi thành công {len(cleaned_items)} thông báo vắng / kết thúc môn tới Phòng QTTB!{email_suffix}",
        "request_success"
    )
    return jsonify({
        'success': True,
        'count': len(cleaned_items),
        'redirect_url': url_for('cancellation_page')
    })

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
    lan_blocked_count = 0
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
        elif r_state == 'lan_wan_blocked':
            lan_blocked_count += 1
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
        'lan_blocked_count': lan_blocked_count,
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
    wl_linked_keys = set()
    for r in all_work_logs:
        d = dict(r)
        d['duration_info'] = calculate_worklog_duration(d.get('work_date'), d.get('completed_date'), d.get('status'))
        enriched_work_logs.append(d)
        if d.get('source_type') and d.get('source_id'):
            wl_linked_keys.add((str(d['source_type']), int(d['source_id'])))

    worklog_data = {
        'records': enriched_work_logs,
        'total_count': wl_total,
        'completed_count': wl_completed,
        'in_progress_count': wl_in_progress,
        'linked_keys': wl_linked_keys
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
    try:
        from semester_word_reports import list_semester_snapshots
        semester_snapshots = list_semester_snapshots()
    except Exception:
        semester_snapshots = {}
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
        local_admin_cfg=get_local_admin_config(),
        teacher_passcode=teacher_passcode,
        verified_users=verified_users,
        blocked_users=blocked_users,
        blocked_emails=blocked_emails,
        admin_permissions=admin_permissions,
        equipment_data=equipment_data,
        semester_snapshots=semester_snapshots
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
        flash("Vui lòng nhập Tên / Model thiết bị!", "warning")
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
    flash(f"Đã thêm '{name}' (SL: {quantity}) vào {label}!", "success")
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
        flash("Không tìm thấy thiết bị!", "danger")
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
        flash(f"{verb} '{row['name']}': ĐÃ HẾT KHO (Tồn: 0)! Vui lòng lên kế hoạch nhập bổ sung.", "danger")
    elif new_qty <= min_st:
        flash(f"{verb} '{row['name']}': Tồn kho còn {new_qty} (≤ ngưỡng {min_st} — Sắp hết kho!).", "warning")
    else:
        flash(f"{verb} '{row['name']}' thành công! Tồn kho hiện tại: {new_qty}.", "success")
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
        flash(f"Đã cập nhật thiết bị '{row['name']}'!", "success")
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
    flash(f"Đã xóa thiết bị '{row['name'] if row else asset_id}'.", "info")
    return redirect(url_for('admin_panel', tab='equipment', eq_view=eq_view))

@app.route('/api/network-heartbeat', methods=['POST'])
def api_network_heartbeat():
    """[#QTTB-03 Hybrid Push] API nhận dữ liệu quét 8 Router (full telemetry hoặc ping-only, hỗ trợ gzip) từ B42Lab NetAgent tại trường."""
    import gzip as _gzip
    import hmac as _hmac
    if (request.headers.get('Content-Encoding') or '').strip().lower() == 'gzip':
        try:
            raw_gz = request.get_data(cache=False)
            data = json.loads(_gzip.decompress(raw_gz).decode('utf-8', errors='replace')) if raw_gz else {}
            if not isinstance(data, dict):
                data = {}
        except Exception:
            return jsonify({'success': False, 'message': 'Invalid gzip payload'}), 400
    else:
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

    flash("Đã lưu cấu hình IP WAN, Port, Model (GCC6010 / AirPro) & 2 Tài khoản Admin cho 8 Router!", "success")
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
    return_tab = (request.form.get('return_tab') or 'settings').strip()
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
    flash("Đã cập nhật khung giờ 4 Ca học thành công!", "success")
    return redirect(url_for('admin_panel', tab=return_tab))


@app.route('/admin/export-usage-report')
@admin_required
def export_usage_report():
    """Xuất báo cáo Excel hiệu suất sử dụng PC 8 phòng theo Tuần / Tháng / Học kỳ."""
    mode = (request.args.get('mode') or 'week').strip().lower()
    if mode not in ('week', 'month', 'semester'):
        mode = 'week'
    conn = get_db_connection()
    buf, _ = build_usage_excel_report(conn, mode=mode)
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


@app.route('/admin/export-start-semester-word')
@admin_required
def export_start_semester_word():
    """Xuất file Word (.docx) Báo cáo ĐẦU HỌC KỲ (HK1 hoặc HK2) chuẩn Phòng QTTB (CSLT)."""
    from semester_word_reports import build_start_semester_word_report
    academic_year = (request.args.get('academic_year') or '2026-2027').strip()
    semester_key = (request.args.get('semester') or 'HK1').strip().upper()
    buf, filename = build_start_semester_word_report(
        academic_year=academic_year,
        semester_key=semester_key,
    )
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )


@app.route('/admin/export-end-semester-word')
@admin_required
def export_end_semester_word():
    """Xuất file Word (.docx) Báo cáo CUỐI HỌC KỲ (HK1 hoặc HK2) gồm TKB + Vận hành hệ thống."""
    from semester_word_reports import build_end_semester_word_report
    academic_year = (request.args.get('academic_year') or '2026-2027').strip()
    semester_key = (request.args.get('semester') or 'HK1').strip().upper()
    from_date = (request.args.get('from_date') or '').strip()
    to_date = (request.args.get('to_date') or '').strip()
    buf, filename = build_end_semester_word_report(
        academic_year=academic_year,
        semester_key=semester_key,
        from_date=from_date,
        to_date=to_date,
    )
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )


@app.route('/admin/export-annual-summary-word')
@admin_required
def export_annual_summary_word():
    """Xuất file Word (.docx) Báo cáo TỔNG KẾT CẢ NĂM HỌC (HK1 + HK2) từ bản Chốt sổ (Snapshot)."""
    from semester_word_reports import build_annual_summary_word_report
    academic_year = (request.args.get('academic_year') or '2026-2027').strip()
    buf, filename = build_annual_summary_word_report(academic_year=academic_year)
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )


@app.route('/admin/snapshot-semester', methods=['POST'])
@admin_required
def snapshot_semester():
    """Chốt sổ (Lưu Snapshot) số liệu Học kỳ 1 hoặc Học kỳ 2 trước khi xóa TKB chuyển sang kỳ mới."""
    from semester_word_reports import capture_semester_snapshot
    academic_year = (request.form.get('academic_year') or '2026-2027').strip()
    semester_key = (request.form.get('semester') or 'HK1').strip().upper()
    from_date = (request.form.get('from_date') or '').strip()
    to_date = (request.form.get('to_date') or '').strip()
    res = capture_semester_snapshot(
        academic_year=academic_year,
        semester_key=semester_key,
        saved_by=get_current_user_email() or 'Admin',
        from_date=from_date,
        to_date=to_date,
    )
    flash(
        f"Đã chốt sổ {res['semester_key']} năm học {res['academic_year']} thành công ({res['total_ca']}/192 ca – {res['util_rate']}%). Bạn có thể yên tâm xóa TKB cũ để nhập kỳ mới!",
        "success"
    )
    return redirect(url_for('admin_panel', tab='reports'))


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
        flash("Vui lòng nhập đầy đủ Ngày, Tên nhân sự và Số giờ tăng ca hợp lệ!", "warning")
        return redirect(url_for('admin_panel', tab='overtime'))

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO overtime_records (ot_date, staff_name, role, start_time, end_time, hours, purpose, status, notes)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (ot_date, staff_name, role, start_time, end_time, hours, purpose, status, notes))
    conn.commit()
    conn.close()

    target_month = ot_date[:7] if len(ot_date) >= 7 else 'all'
    flash(f"Đã ghi nhận lịch tăng ca cho {staff_name} ({hours:g} giờ - {ot_date}) thành công!", "success")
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
        flash(f"Đã cập nhật trạng thái ca tăng ca của {row['staff_name']} sang '{st_text}'!", "success")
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
    flash("Đã xóa bản ghi tăng ca thành công!", "success")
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
    raw_completed_date = (request.form.get('completed_date') or '').strip()
    created_by = get_current_user_email() or 'Admin'
    today_iso = get_vn_today_iso()
    if raw_completed_date:
        completed_date = raw_completed_date
        status = 'completed'
    elif status == 'completed':
        completed_date = today_iso
    else:
        completed_date = None

    if not content:
        flash("Vui lòng nhập nội dung công việc!", "warning")
        return redirect(url_for('admin_panel', tab='worklog'))

    conn = get_db_connection()
    conn.execute('''
        INSERT INTO work_logs (work_date, shift_name, category, target_rooms, content, notes, priority, status, created_by, completed_date, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (work_date, shift_name, category, target_rooms, content, notes, priority, status, created_by, completed_date, get_vn_now_iso()))
    conn.commit()
    conn.close()

    flash("Đã thêm công việc mới vào Nhật ký công việc!", "success")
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
    raw_completed_date = (request.form.get('completed_date') or '').strip()

    if not content:
        flash("Nội dung công việc không được để trống!", "warning")
        return redirect(url_for('admin_panel', tab='worklog'))

    today_iso = get_vn_today_iso()
    conn = get_db_connection()
    row = conn.execute("SELECT status, completed_date FROM work_logs WHERE id = ?", (log_id,)).fetchone()
    if raw_completed_date:
        completed_date = raw_completed_date
        status = 'completed'
    elif status == 'completed':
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

    flash(f"Đã cập nhật công việc #{log_id} thành công!", "success")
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
            flash(f"Đã chuyển trạng thái sang 'Hoàn thành' (Thời gian xử lý: {dur['label']})!", "success")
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
    flash("Đã xóa bản ghi công việc thành công!", "success")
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
        flash(f"Đã xóa {len(selected_ids)} công việc được chọn khỏi Nhật ký!", "success")
    else:
        flash("Chưa có công việc nào được chọn để xóa.", "warning")
    return redirect(url_for('admin_panel', tab='worklog'))


@app.route('/admin/worklog/from-request', methods=['POST'])
@admin_required
def add_worklog_from_request():
    """Chuyển 1 yêu cầu từ User (booking / cancellation / issue) thành đầu công việc 'Đang thực hiện' trong Nhật ký công việc."""
    data = request.get_json(silent=True) or request.form
    req_type = (data.get('req_type') or '').strip().lower()
    try:
        req_id = int(data.get('req_id'))
    except (ValueError, TypeError):
        return jsonify({'success': False, 'message': 'Mã yêu cầu không hợp lệ.'}), 400

    if req_type not in ('booking', 'cancellation', 'issue'):
        return jsonify({'success': False, 'message': 'Loại yêu cầu không hợp lệ.'}), 400

    conn = get_db_connection()
    existing = conn.execute(
        "SELECT id FROM work_logs WHERE source_type = ? AND source_id = ?",
        (req_type, req_id)
    ).fetchone()
    if existing:
        conn.close()
        return jsonify({
            'success': True,
            'already_exists': True,
            'log_id': existing['id'],
            'message': 'Yêu cầu này đã được đưa vào Nhật ký công việc trước đó.'
        })

    if req_type == 'booking':
        rec = conn.execute("SELECT * FROM booking_requests WHERE id = ?", (req_id,)).fetchone()
        if not rec:
            conn.close()
            return jsonify({'success': False, 'message': 'Không tìm thấy yêu cầu đăng ký.'}), 404
        rec_d = dict(rec)
        room_str = f"P.{rec_d['room']}" if rec_d.get('room') else 'Toàn bộ'
        sw = (rec_d.get('software_required') or '').strip()
        inet = (rec_d.get('internet_requirement') or '').strip()
        purpose_txt = (rec_d.get('purpose') or '').strip()
        is_exam = ('thi' in purpose_txt.lower())
        subj = (rec_d.get('subject_name') or purpose_txt or 'Mượn phòng thực hành').strip()
        category = 'network' if (is_exam and inet) else ('software' if sw else 'other')
        priority = 'high' if is_exam else 'medium'
        sp_txt = f"{float(rec_d['start_period']):g}-{float(rec_d['end_period']):g}" if (rec_d.get('start_period') is not None and rec_d.get('end_period') is not None) else ''
        tag_lbl = "Phòng Thi" if is_exam else "Phòng Học"
        content = f"[{tag_lbl} #{req_id}] {room_str} • {subj} (Ngày {rec_d.get('study_period') or '—'}, Thứ {rec_d.get('day_of_week')}, Tiết {sp_txt})"
        if inet:
            content += f"\nYêu cầu Internet (Thi): {inet}"
        if sw:
            content += f"\nPhần mềm yêu cầu: {sw}"
        notes = f"Người gửi: {rec_d.get('requester_name') or '—'} ({rec_d.get('department') or '—'}) • Email: {rec_d.get('email') or '—'}"

    elif req_type == 'issue':
        rec = conn.execute("SELECT * FROM issue_reports WHERE id = ?", (req_id,)).fetchone()
        if not rec:
            conn.close()
            return jsonify({'success': False, 'message': 'Không tìm thấy báo cáo sự cố.'}), 404
        room_str = f"P.{rec['room']}" if rec['room'] else 'Toàn bộ'
        cat_raw = (rec['issue_category'] or '').lower()
        if 'mạng' in cat_raw or 'internet' in cat_raw or 'công tác thi' in cat_raw:
            category = 'network'
        elif 'phần mềm' in cat_raw or 'hệ điều hành' in cat_raw:
            category = 'software'
        else:
            category = 'hardware'
        priority = 'high'
        tag_lbl = "Hỗ trợ thi/Mạng" if 'công tác thi' in cat_raw else "Hỗ trợ KT"
        content = f"[{tag_lbl} #{req_id}] {room_str} ({rec['machine_number'] or '—'}) • {rec['issue_category'] or 'Hỗ trợ kỹ thuật'}\nMô tả: {rec['description'] or ''}"
        notes = f"Người báo: {rec['reporter_name'] or '—'} ({rec['department'] or '—'}) • Email: {rec['email'] or '—'}"

    else:  # cancellation
        rec = conn.execute("SELECT * FROM cancellations WHERE id = ?", (req_id,)).fetchone()
        if not rec:
            conn.close()
            return jsonify({'success': False, 'message': 'Không tìm thấy thông báo nghỉ.'}), 404
        room_str = f"P.{rec['room']}" if rec['room'] else 'Toàn bộ'
        category = 'other'
        priority = 'medium'
        content = f"[Báo vắng #{req_id}] {room_str} • Ngày {rec['cancel_date'] or '—'} ({rec['period'] or '—'})\nLý do: {rec['reason'] or 'Báo nghỉ đột xuất'}"
        notes = f"Giảng viên: {rec['teacher_name'] or '—'} ({rec['department'] or '—'}) • Email: {rec['email'] or '—'}"

    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO work_logs (
            work_date, shift_name, category, target_rooms, content, notes,
            priority, status, created_by, created_at, source_type, source_id
        ) VALUES (?, 'Trong ngày', ?, ?, ?, ?, ?, 'in_progress', ?, ?, ?, ?)
    ''', (
        get_vn_today_iso(), category, room_str, content, notes,
        priority, get_current_user_email() or 'Admin', get_vn_now_iso(),
        req_type, req_id
    ))
    new_id = cursor.lastrowid
    conn.commit()
    conn.close()

    return jsonify({
        'success': True,
        'already_exists': False,
        'log_id': new_id,
        'message': f"Đã thêm vào Nhật ký công việc (#{new_id} — Đang thực hiện)!"
    })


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
        flash("Vui lòng nhập tên đợt triển khai mới!", "warning")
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

    flash(f"Đã khởi tạo đợt triển khai '{campaign_name}' cho 8 phòng máy!", "success")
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
        flash(f"Đã xóa đợt triển khai '{campaign_name}'!", "success")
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


@app.route('/admin/settings/local-admin', methods=['POST'])
@admin_required
def update_local_admin_settings():
    """Super Admin cập nhật cấu hình đăng nhập Admin cục bộ (Bật/Tắt, Username, Tên hiển thị, Đổi mật khẩu)."""
    return_tab = (request.form.get('return_tab') or 'settings').strip()
    if get_user_admin_role() != 'super_admin':
        flash("Chỉ Super Admin mới có quyền thay đổi cấu hình đăng nhập Admin cục bộ!", "danger")
        return redirect(url_for('admin_panel', tab=return_tab))

    enabled = '1' if request.form.get('local_admin_enabled') == '1' else '0'
    username = (request.form.get('local_admin_username') or '').strip()
    display_name = (request.form.get('local_admin_display_name') or '').strip()
    raw_login_path = (request.form.get('local_admin_path') or '').strip()
    login_path = sanitize_local_admin_path(raw_login_path)
    new_password = request.form.get('local_admin_new_password') or ''
    confirm_password = request.form.get('local_admin_confirm_password') or ''

    if len(username) < 3 or any(ch.isspace() for ch in username):
        flash("Tên đăng nhập cục bộ phải có ít nhất 3 ký tự và không chứa khoảng trắng.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    if len(login_path) < 4 or login_path in _RESERVED_LOCAL_PATHS:
        flash("Đường dẫn đăng nhập ẩn phải có ít nhất 4 ký tự (a-z, 0-9, -, _) và không trùng đường dẫn hệ thống.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    if not display_name:
        display_name = 'Quản trị viên Cục bộ'

    conn = get_db_connection()
    current_cfg = get_local_admin_config(conn=conn, include_hash=True)
    new_pw_hash = current_cfg['password_hash']

    if new_password or confirm_password:
        if len(new_password) < 6:
            conn.close()
            flash("Mật khẩu mới phải có ít nhất 6 ký tự.", "warning")
            return redirect(url_for('admin_panel', tab=return_tab))
        if new_password != confirm_password:
            conn.close()
            flash("Mật khẩu mới và Xác nhận mật khẩu không khớp.", "warning")
            return redirect(url_for('admin_panel', tab=return_tab))
        new_pw_hash = generate_password_hash(new_password)

    if enabled == '1' and not new_pw_hash:
        conn.close()
        flash("Vui lòng thiết lập mật khẩu trước khi bật đăng nhập Admin cục bộ.", "warning")
        return redirect(url_for('admin_panel', tab=return_tab))

    updated_at = get_vn_now_str()
    updates = {
        'local_admin_enabled': enabled,
        'local_admin_username': username,
        'local_admin_display_name': display_name,
        'local_admin_path': login_path,
        'local_admin_password_hash': new_pw_hash,
        'local_admin_updated_at': updated_at,
    }
    for k, v in updates.items():
        conn.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES (?, ?)", (k, v))
    conn.commit()
    conn.close()

    if session.get('auth_method') == 'local_admin':
        session['user_name'] = display_name

    pw_note = " (đã cập nhật mật khẩu mới)" if new_password else ""
    state_str = "ĐANG BẬT" if enabled == '1' else "ĐANG TẮT"
    flash(f"Đã lưu cấu hình Admin cục bộ ({state_str}, tài khoản: {username}, URL: /{login_path}){pw_note}.", "success")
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
    if get_user_admin_role() != 'super_admin':
        flash("Chỉ Super Admin (mlhang@hcmus.edu.vn) mới có quyền thêm hoặc thay đổi phân quyền!", "danger")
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
        flash(f"Đã cấp quyền Contributor (Chỉ xem) cho tài khoản {email} thành công!", "success")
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
    if get_user_admin_role() != 'super_admin':
        flash("Chỉ Super Admin (mlhang@hcmus.edu.vn) mới có quyền thu hồi phân quyền!", "danger")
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
    flash(f"Đã thu hồi quyền Contributor của tài khoản {row['email']}.", "info")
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
        req_d = dict(req)
        is_sw_req = (req_d.get('request_type') == 'software')
        if new_status == 'Approved' and req['status'] != 'Approved' and not is_sw_req:
            purpose_txt = (req_d.get('purpose') or '').strip()
            is_exam = ('thi' in purpose_txt.lower())
            schedule_type = 'exam' if is_exam else 'study'
            exam_time_range = extract_exam_time_range(purpose_txt) if is_exam else ''
            inet_req = (req_d.get('internet_requirement') or '').strip()
            class_code = req['class_code'] if req['class_code'] else ('PHÒNG THI' if is_exam else 'MƯỢN PHÒNG')
            subject_name = req['subject_name'] if req['subject_name'] else purpose_txt
            department = req['department'] if req['department'] else req['requester_name']
            study_period = normalize_study_period_str(req['study_period']) if req['study_period'] else get_vn_today().strftime('%d/%m/%Y')
            note_parts = []
            if is_exam:
                note_parts.append(f"Lịch Thi ({exam_time_range})" if exam_time_range else "Lịch Thi")
            if inet_req:
                note_parts.append(f"Mạng: {inet_req}")
            if (req_d.get('software_required') or '').strip():
                note_parts.append(f"PM: {req_d['software_required'].strip()}")
            sched_notes = " | ".join(note_parts)

            conn.execute('''
                INSERT INTO schedules (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, is_ended_early, notes, schedule_type, internet_requirement, exam_time_range)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, 0, ?, ?, ?, ?)
            ''', (req['room'], req['day_of_week'], req['start_period'], req['end_period'], class_code, subject_name, department, study_period, sched_notes, schedule_type, inet_req, exam_time_range))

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
            flash(f"Đã đánh dấu kết thúc sớm môn '{row['subject_name']}' (P.{row['room']}). Ca máy này đã chuyển sang Khóa cửa và giải phóng phòng trống!", "warning")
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
        flash(f"Đã xóa môn '{row['subject_name']}'{cls_info} (P.{row['room']}) khỏi Lịch học.", "success")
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
        flash(f"Đã xóa {len(selected_ids)} lịch môn học được chọn khỏi Thời khóa biểu!", "success")
    else:
        flash("Chưa có môn học nào được chọn để xóa.", "warning")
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
            'notes': request.form.get('notes', ''),
            'schedule_type': request.form.get('schedule_type', 'study'),
            'internet_requirement': request.form.get('internet_requirement', '')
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
        schedule_type = 'exam' if (item.get('schedule_type') or '').strip().lower() == 'exam' else 'study'
        internet_requirement = (item.get('internet_requirement') or '').strip() if schedule_type == 'exam' else ''

        validated_rows.append((
            room, day_of_week, start_period, end_period,
            class_code, subject_name, department, study_period, num_weeks, notes,
            schedule_type, internet_requirement
        ))

    conn = get_db_connection()
    for row_vals in validated_rows:
        conn.execute('''
            INSERT INTO schedules (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, is_ended_early, notes, schedule_type, internet_requirement)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?)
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
    schedule_type = 'exam' if (request.form.get('schedule_type') or '').strip().lower() == 'exam' else 'study'
    internet_requirement = (request.form.get('internet_requirement') or '').strip() if schedule_type == 'exam' else ''

    conn = get_db_connection()
    conn.execute('''
        UPDATE schedules
        SET room = ?, day_of_week = ?, start_period = ?, end_period = ?,
            class_code = ?, subject_name = ?, department = ?, study_period = ?,
            num_weeks = ?, notes = ?, schedule_type = ?, internet_requirement = ?
        WHERE id = ?
    ''', (room, day_of_week, start_period, end_period, class_code, subject_name, department, study_period, num_weeks, notes, schedule_type, internet_requirement, schedule_id))
    conn.commit()
    conn.close()

    flash(f"Đã cập nhật lịch môn '{subject_name}' (Phòng {room}, Thứ {day_of_week}) thành công.", "success")
    return redirect(url_for('admin_panel', tab='schedules', schedule_filter=schedule_filter))


def _is_schedule_active_on_day(row_dict, target_date):
    """Kiểm tra một bản ghi schedules có hiệu lực vào đúng ngày target_date hay không."""
    if int(row_dict.get('is_ended_early') or 0) == 1:
        return False
    sp_dt = parse_study_period_date(row_dict.get('study_period') or '')
    if not sp_dt:
        return True
    num_weeks = max(1, int(row_dict.get('num_weeks') or 15))
    sp_monday = sp_dt - datetime.timedelta(days=sp_dt.weekday())
    target_monday = target_date - datetime.timedelta(days=target_date.weekday())
    week_num = ((target_monday - sp_monday).days // 7) + 1
    return 1 <= week_num <= num_weeks


def _map_periods_to_cas(start_p, end_p):
    """Ánh xạ khoảng tiết (start_p..end_p) sang danh sách Ca (1..4)."""
    cas = []
    # Ca 1: Tiết 1 - 3.5 | Ca 2: Tiết 3.5 - 5 | Ca 3: Tiết 6 - 8.5 | Ca 4: Tiết 8.5 - 10
    if start_p < 3.5 and end_p > 1:
        cas.append(1)
    if start_p < 5.5 and end_p > 3.5:
        cas.append(2)
    if start_p < 8.5 and end_p > 5.5:
        cas.append(3)
    if end_p > 8.5:
        cas.append(4)
    return cas or [1]


def _check_cancellation_match(cancels_for_day, room, start_p, end_p):
    """Kiểm tra có đơn Báo vắng (Approved) trùng phòng & khung tiết trong ngày hay không."""
    for c in cancels_for_day:
        if normalize_room_code(c.get('room')) != room:
            continue
        p_txt = (c.get('period') or '').lower()
        if not p_txt or 'cả ngày' in p_txt:
            return c
        if ('sáng' in p_txt or 'ca 1' in p_txt or 'ca 2' in p_txt) and start_p <= 5:
            return c
        if ('chiều' in p_txt or 'ca 3' in p_txt or 'ca 4' in p_txt) and end_p >= 6:
            return c
        nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', p_txt)]
        if len(nums) >= 2:
            if max(start_p, nums[0]) < min(end_p, nums[1]):
                return c
        elif len(nums) == 1:
            if start_p <= nums[0] <= end_p:
                return c
    return None


@app.route('/admin/print-door-schedule')
@admin_required
def print_door_schedule():
    """Trang Xem trước & In A4 Phiếu Lịch Mở Cửa Phòng Máy (Theo Ngày 8x4 hoặc Theo Tuần, lọc Học/Thi)."""
    mode = (request.args.get('mode') or 'day').strip().lower()
    if mode not in ('day', 'week'):
        mode = 'day'
    filter_type = (request.args.get('type') or 'all').strip().lower()
    if filter_type not in ('all', 'study', 'exam'):
        filter_type = 'all'
    filter_room = (request.args.get('room') or 'all').strip()

    raw_date = (request.args.get('date') or '').strip()
    try:
        target_date = datetime.datetime.strptime(raw_date, '%Y-%m-%d').date() if raw_date else get_vn_today()
    except Exception:
        target_date = get_vn_today()

    rooms_list = ['5.1', '5.2', '5.3', '6.1', '6.2', '6.3', '6.5', '6.6']
    if filter_room != 'all' and filter_room not in rooms_list:
        filter_room = 'all'
    active_rooms = rooms_list if filter_room == 'all' else [filter_room]

    conn = get_db_connection()
    ca_cfg = get_ca_time_config(conn)
    all_scheds = [dict(r) for r in conn.execute("SELECT * FROM schedules ORDER BY room, day_of_week, start_period").fetchall()]
    all_cancels = [dict(r) for r in conn.execute("SELECT * FROM cancellations WHERE status = 'Approved'").fetchall()]
    conn.close()

    # Chuẩn hóa thời gian 4 ca
    ca_headers = [
        {'num': 1, 'label': 'Ca 1', 'time': f"{ca_cfg.get('ca1', {}).get('start', '07:40')} – {ca_cfg.get('ca1', {}).get('end', '09:50')}"},
        {'num': 2, 'label': 'Ca 2', 'time': f"{ca_cfg.get('ca2', {}).get('start', '09:50')} – {ca_cfg.get('ca2', {}).get('end', '12:00')}"},
        {'num': 3, 'label': 'Ca 3', 'time': f"{ca_cfg.get('ca3', {}).get('start', '12:40')} – {ca_cfg.get('ca3', {}).get('end', '14:50')}"},
        {'num': 4, 'label': 'Ca 4', 'time': f"{ca_cfg.get('ca4', {}).get('start', '14:50')} – {ca_cfg.get('ca4', {}).get('end', '17:00')}"},
    ]

    # Xác định các ngày cần xử lý
    monday = target_date - datetime.timedelta(days=target_date.weekday())
    if mode == 'day':
        days_to_process = [target_date]
    else:
        days_to_process = [monday + datetime.timedelta(days=i) for i in range(6)]  # T2 -> T7

    weekday_names = {0: 'Thứ 2', 1: 'Thứ 3', 2: 'Thứ 4', 3: 'Thứ 5', 4: 'Thứ 6', 5: 'Thứ 7', 6: 'Chủ Nhật'}

    # Map cancellations theo ngày YYYY-MM-DD
    cancels_by_date = {}
    for c in all_cancels:
        c_dt = parse_study_period_date(c.get('cancel_date') or '')
        if c_dt:
            cancels_by_date.setdefault(c_dt.strftime('%Y-%m-%d'), []).append(c)

    # Xây dựng dữ liệu
    day_matrix = {r: {1: [], 2: [], 3: [], 4: []} for r in active_rooms}
    week_rows = []
    summary = {'total_open': 0, 'exam_count': 0, 'study_count': 0, 'cancelled_count': 0}

    for dt in days_to_process:
        dow = dt.weekday() + 2  # Mon=2..Sun=8
        if dow > 7:
            continue
        dt_iso = dt.strftime('%Y-%m-%d')
        dt_vn = dt.strftime('%d/%m/%Y')
        day_cancels = cancels_by_date.get(dt_iso, [])

        for s in all_scheds:
            r_code = normalize_room_code(s.get('room'))
            if r_code not in active_rooms:
                continue
            if int(s.get('day_of_week') or 0) != dow:
                continue
            if not _is_schedule_active_on_day(s, dt):
                continue

            s_type = (s.get('schedule_type') or 'study').strip().lower()
            if s_type not in ('study', 'exam'):
                s_type = 'study'
            # Nhận diện bổ sung nếu lớp có ghi 'PHÒNG THI' hoặc 'THI' rõ ràng ở class_code
            if s_type == 'study' and (s.get('class_code') or '').strip().upper() == 'PHÒNG THI':
                s_type = 'exam'

            if filter_type != 'all' and s_type != filter_type:
                continue

            sp = float(s.get('start_period') or 1)
            ep = float(s.get('end_period') or 5)
            cancel_match = _check_cancellation_match(day_cancels, r_code, sp, ep)
            inet_req = (s.get('internet_requirement') or '').strip()
            cas = _map_periods_to_cas(sp, ep)

            entry = {
                'date_vn': dt_vn,
                'weekday_label': weekday_names.get(dt.weekday(), f'Thứ {dow}'),
                'room': r_code,
                'start_period': f"{sp:g}",
                'end_period': f"{ep:g}",
                'ca_label': ' + '.join(f"Ca {c}" for c in cas),
                'subject_name': s.get('subject_name') or '—',
                'class_code': s.get('class_code') or '',
                'department': s.get('department') or '',
                'schedule_type': s_type,
                'internet_requirement': inet_req,
                'notes': (s.get('notes') or '').strip(),
                'is_cancelled': bool(cancel_match),
                'cancel_reason': (cancel_match.get('reason') or 'GV báo nghỉ') if cancel_match else '',
            }

            if entry['is_cancelled']:
                summary['cancelled_count'] += 1
            else:
                summary['total_open'] += 1
                if s_type == 'exam':
                    summary['exam_count'] += 1
                else:
                    summary['study_count'] += 1

            week_rows.append(entry)
            if mode == 'day':
                for c_num in cas:
                    day_matrix[r_code][c_num].append(entry)

    week_rows.sort(key=lambda x: (x['date_vn'], float(x['start_period']), x['room']))
    saturday = monday + datetime.timedelta(days=5)

    return render_template(
        'print_door_schedule.html',
        mode=mode,
        filter_type=filter_type,
        filter_room=filter_room,
        target_date_iso=target_date.strftime('%Y-%m-%d'),
        target_date_vn=target_date.strftime('%d/%m/%Y'),
        target_weekday=weekday_names.get(target_date.weekday(), ''),
        week_range_vn=f"{monday.strftime('%d/%m/%Y')} – {saturday.strftime('%d/%m/%Y')}",
        rooms_list=rooms_list,
        active_rooms=active_rooms,
        ca_headers=ca_headers,
        day_matrix=day_matrix,
        week_rows=week_rows,
        summary=summary,
        printed_at=get_vn_now_str('%H:%M %d/%m/%Y'),
    )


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
