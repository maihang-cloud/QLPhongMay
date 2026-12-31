"""Phân hệ xử lý nghiệp vụ Thời khóa biểu: chuẩn hóa ngày/phòng, khung giờ thi, phòng trống và kiểm tra trùng lịch."""

import re
import datetime
from database import get_db_connection
from report_exporter import ROOMS_LIST, parse_report_date as parse_study_period_date
from timezone_utils import get_vn_today


def get_vn_weekday_label(date_str):
    """Chuyển đổi chuỗi ngày YYYY-MM-DD (hoặc DD/MM/YYYY) sang Thứ tiếng Việt."""
    d_obj = parse_study_period_date(date_str)
    if not d_obj:
        return ''
    wd = d_obj.weekday()  # 0=Mon .. 6=Sun
    return 'Chủ Nhật' if wd == 6 else f'Thứ {wd + 2}'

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


def extract_exam_time_range(text):
    """Trích xuất khung giờ thi dạng HH:MM - HH:MM từ chuỗi mục đích hoặc ghi chú (nếu có)."""
    if not text:
        return ''
    m = re.search(r'(\d{1,2}:\d{2})\s*[-–]\s*(\d{1,2}:\d{2})', str(text))
    if not m:
        return ''
    return f"{m.group(1)} - {m.group(2)}"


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

    s_type = (d.get('schedule_type') or '').strip().lower()
    if s_type not in ('study', 'exam'):
        s_type = 'exam' if (d.get('class_code') or '').strip().upper() == 'PHÒNG THI' else 'study'
    d['schedule_type'] = s_type
    d['is_exam'] = (s_type == 'exam')
    ex_time = (d.get('exam_time_range') or '').strip()
    if not ex_time and d['is_exam']:
        ex_time = extract_exam_time_range(d['notes'])
    d['exam_time_range'] = ex_time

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
            'message': 'Vui lòng chọn đầy đủ Thứ, Tiết bắt đầu và Tiết kết thúc!'
        }
    if req_start >= req_end or req_start < 1 or req_end > 10:
        return {
            'is_free': False,
            'assigned_room': None,
            'free_rooms': [],
            'conflict_detail': 'Khung tiết không hợp lệ.',
            'message': 'Tiết học phải nằm trong khoảng 1 đến 10 và Tiết bắt đầu phải nhỏ hơn Tiết kết thúc!'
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
            'message': f"Không thể gửi yêu cầu: {day_str} ngày {date_disp} ({period_str}) hiện tất cả 8 phòng máy đều đã kín lịch! Vui lòng chọn khung tiết hoặc ngày khác."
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
        'message': f"Phòng P.{req_room} bị trùng lịch vào {day_str} ngày {date_disp} ({period_str}) — {c_reason}.{suggest}"
    }


