"""Hệ thống gửi Email thông báo kết quả tự động cho Giảng viên và Quản trị viên (SMTP)."""

import os
import re
import html as html_lib
import smtplib
import threading
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.header import Header
from email.utils import formataddr
from flask import url_for
from database import get_db_connection
from timezone_utils import get_vn_now_str
from services.auth_service import SUPER_ADMIN_EMAIL
from services.schedule_service import get_vn_weekday_label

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
        type_title = "YÊU CẦU ĐĂNG KÝ PHÒNG HỌC / PHÒNG THI"
        day_str = f"Thứ {rec.get('day_of_week')}"
        period_str = f"Tiết {rec.get('start_period'):g} - {rec.get('end_period'):g}" if isinstance(rec.get('start_period'), (int, float)) else f"Tiết {rec.get('start_period')} - {rec.get('end_period')}"
        subj_info = rec.get('subject_name') or rec.get('purpose') or 'Mượn phòng máy'
        subject = f"Phản hồi yêu cầu đăng ký phòng máy P.{room} ({day_str}, {period_str}) - Phòng máy tính B4.2"

        if new_status == 'Processing':
            status_badge = "ĐÃ TIẾP NHẬN"
            badge_bg, badge_color = "#E0F2FE", "#0369A1"
            lead_msg = f"Bộ phận Quản lý Phòng máy (Phòng QTTB) đã tiếp nhận yêu cầu đăng ký <strong>Phòng {room}</strong> của Quý Thầy/Cô và đang tiến hành kiểm tra lịch phòng / chuẩn bị phần mềm."
        elif new_status == 'Approved':
            status_badge = "ĐÃ DUYỆT MƯỢN PHÒNG"
            badge_bg, badge_color = "#DCFCE7", "#15803D"
            lead_msg = f"Yêu cầu đăng ký <strong>Phòng {room}</strong> ({day_str}, {period_str}) của Quý Thầy/Cô đã được <strong>DUYỆT</strong> và cập nhật vào Thời khóa biểu vận hành phòng máy."
        else:
            status_badge = "TỪ CHỐI YÊU CẦU"
            badge_bg, badge_color = "#FEE2E2", "#B91C1C"
            lead_msg = f"Rất tiếc, yêu cầu đăng ký <strong>Phòng {room}</strong> ({day_str}, {period_str}) của Quý Thầy/Cô đã bị <strong>TỪ CHỐI</strong> (thông tin gửi không hợp lệ hoặc trùng lịch). Quý Thầy/Cô vui lòng xem lý do phản hồi bên dưới."

        detail_rows = [
            ("Người đăng ký", f"{user_name} ({rec.get('department') or 'Đơn vị'})"),
            ("Phòng máy", f"Phòng {room} - Tòa B4.2"),
            ("Ngày & Thời gian", f"Ngày {rec.get('study_period') or 'Hiện tại'} ({day_str}) | {period_str}"),
            ("Môn học / Lớp", f"{subj_info} {(' - Lớp ' + str(rec.get('class_code'))) if rec.get('class_code') else ''}"),
            ("Mục đích & Phần mềm", f"{rec.get('purpose') or 'Giảng dạy'}{(' - Phần mềm yêu cầu: ' + str(rec.get('software_required'))) if rec.get('software_required') else ''}")
        ]
        if (rec.get('internet_requirement') or '').strip():
            detail_rows.append(("Yêu cầu Internet (Thi)", str(rec.get('internet_requirement')).strip()))

    elif req_type == 'issue':
        user_name = rec.get('reporter_name') or user_email.split('@')[0]
        type_title = "YÊU CẦU HỖ TRỢ KỸ THUẬT PHÒNG MÁY"
        machine_no = rec.get('machine_number') or 'N/A'
        subject = f"Phản hồi yêu cầu hỗ trợ kỹ thuật P.{room} ({machine_no}) - Phòng máy tính B4.2"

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
            type_title = "YÊU CẦU ĐĂNG KÝ PHÒNG HỌC / PHÒNG THI"
            day_str = f"Thứ {rec.get('day_of_week')}"
            period_str = f"Tiết {rec.get('start_period'):g} - {rec.get('end_period'):g}" if isinstance(rec.get('start_period'), (int, float)) else f"Tiết {rec.get('start_period')} - {rec.get('end_period')}"
            subj_info = rec.get('subject_name') or rec.get('purpose') or 'Mượn phòng máy'
            is_exam_tag = "[PHÒNG THI] " if 'thi' in (rec.get('purpose') or '').lower() else ""
            subject = f"{is_exam_tag}[YÊU CẦU ĐĂNG KÝ PHÒNG MỚI] P.{room} - GV {user_name} (Ngày {rec.get('study_period') or '—'}, {day_str}, {period_str})"
            lead_msg = f"Giảng viên <strong>{html_lib.escape(str(user_name))}</strong> vừa gửi yêu cầu đăng ký <strong>Phòng {room}</strong> ({html_lib.escape(str(rec.get('purpose') or 'Giảng dạy'))}) qua hệ thống trực tuyến."

            class_suffix = f" - Lớp {rec.get('class_code')}" if rec.get('class_code') else ""
            software_suffix = f" - Phần mềm yêu cầu: {rec.get('software_required')}" if rec.get('software_required') else ""

            detail_rows = [
                ("Giảng viên đăng ký", f"{user_name} ({rec.get('department') or 'Đơn vị'})"),
                ("Email liên hệ", user_email or 'Chưa cung cấp'),
                ("Phòng máy yêu cầu", f"Phòng {room} - Tòa B4.2"),
                ("Ngày & Thời gian", f"Ngày {rec.get('study_period') or 'Hiện tại'} ({day_str}) | {period_str}"),
                ("Môn học / Lớp", f"{subj_info}{class_suffix}"),
                ("Mục đích & Phần mềm", f"{rec.get('purpose') or 'Giảng dạy'}{software_suffix}")
            ]
            if (rec.get('internet_requirement') or '').strip():
                detail_rows.append(("Yêu cầu Internet (Phục vụ thi)", str(rec.get('internet_requirement')).strip()))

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
            type_title = "YÊU CẦU HỖ TRỢ KỸ THUẬT PHÒNG MÁY"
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


