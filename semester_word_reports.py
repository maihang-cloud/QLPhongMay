"""Module xuất trọn bộ 5 Báo cáo Word (.docx) chuẩn mẫu Phòng Quản trị Thiết bị (CSLT):
1. Đầu Học kỳ 1  (Tần suất khai thác TKB đầu HK1)
2. Cuối Học kỳ 1 (TKB + Vận hành hệ thống cuối HK1)
3. Đầu Học kỳ 2  (Tần suất khai thác TKB đầu HK2)
4. Cuối Học kỳ 2 (TKB + Vận hành hệ thống cuối HK2)
5. Tổng kết Cả năm học (So sánh HK1 vs HK2 dựa trên Snapshot đã chốt + Tổng hợp vận hành cả năm)

Quy tắc thống kê chuẩn:
- Các bảng Tần suất khai thác TKB (X/24 ca/phòng/tuần và X/192 ca/toàn hệ thống/tuần) CHỈ tính
  lịch học chính khóa lặp theo tuần; tự động loại trừ lịch thi/mượn phòng ngắn hạn (schedule_type='exam'
  hoặc num_weeks <= 1 hoặc mã lớp PHÒNG THI / MƯỢN PHÒNG) để không bao giờ tràn 24/24 ca/tuần.
- Các ca thi ngắn hạn & mượn phòng đột xuất được thống kê tách riêng ở mục Vận hành hệ thống (Mục 2.3).
"""

import io
import json
import html
import zipfile
from timezone_utils import get_vn_today, get_vn_now_str
import database
from report_exporter import (
    ROOMS_LIST,
    MAX_CA_PER_ROOM_WEEK,
    MAX_CA_SYSTEM_WEEK,
    parse_report_date,
    get_schedule_ca_slots,
    get_ca_time_config_from_db,
)


# =====================================================================
# OPENXML WORD BUILDER HELPERS (TIMES NEW ROMAN — KHÔNG CẦN PYTHON-DOCX)
# =====================================================================

def _xml_esc(val):
    return html.escape(str(val if val is not None else ''), quote=False)


def _w_run(text, sz_pt=13, bold=False, italic=False, color=None):
    sz = int(round(sz_pt * 2))
    color_tag = f'<w:color w:val="{color}"/>' if color else ''
    rpr = (
        f'<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        f'{"<w:b/>" if bold else ""}{"<w:i/>" if italic else ""}'
        f'{color_tag}</w:rPr>'
    )
    parts = str(text if text is not None else '').split('\n')
    runs = []
    for idx, part in enumerate(parts):
        br = '<w:br/>' if idx > 0 else ''
        runs.append(f'<w:r>{rpr}{br}<w:t xml:space="preserve">{_xml_esc(part)}</w:t></w:r>')
    return ''.join(runs)


def _w_p(text="", align="left", sz_pt=13, bold=False, italic=False,
         before=60, after=80, line=276, first_line=0, bold_prefix=None, color=None):
    jc = f'<w:jc w:val="{align}"/>' if align else ''
    ind = f'<w:ind w:firstLine="{first_line}"/>' if first_line else ''
    ppr = f'<w:pPr>{jc}{ind}<w:spacing w:before="{before}" w:after="{after}" w:line="{line}" w:lineRule="auto"/></w:pPr>'
    inner = ""
    if bold_prefix:
        inner += _w_run(bold_prefix, sz_pt=sz_pt, bold=True, italic=italic, color=color)
    if text:
        inner += _w_run(text, sz_pt=sz_pt, bold=bold, italic=italic, color=color)
    return f'<w:p>{ppr}{inner}</w:p>'


def _w_tc(text, width_dxa, align="center", bold=False, sz_pt=11, fill=None,
          color=None, grid_span=1, vmerge=None, border=True):
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ''
    gs = f'<w:gridSpan w:val="{grid_span}"/>' if grid_span and grid_span > 1 else ''
    vm = ''
    if vmerge == 'restart':
        vm = '<w:vMerge w:val="restart"/>'
    elif vmerge == 'continue':
        vm = '<w:vMerge/>'
    if border:
        bdr = (
            '<w:tcBorders>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '</w:tcBorders>'
        )
    else:
        bdr = (
            '<w:tcBorders>'
            '<w:top w:val="none"/><w:bottom w:val="none"/>'
            '<w:left w:val="none"/><w:right w:val="none"/>'
            '</w:tcBorders>'
        )
    tcpr = (
        f'<w:tcPr><w:tcW w:w="{width_dxa}" w:type="dxa"/>{gs}{vm}{bdr}{shd}'
        f'<w:tcMar><w:top w:w="65" w:type="dxa"/><w:bottom w:w="65" w:type="dxa"/>'
        f'<w:left w:w="75" w:type="dxa"/><w:right w:w="75" w:type="dxa"/></w:tcMar>'
        f'<w:vAlign w:val="center"/></w:tcPr>'
    )
    p = _w_p(text, align=align, sz_pt=sz_pt, bold=bold, before=0, after=0, line=240, color=color)
    return f'<w:tc>{tcpr}{p}</w:tc>'


def _w_simple_table(headers, rows, col_widths, alignments=None, sz_pt=11, red_total_cols=None):
    alignments = alignments or ['center'] * len(headers)
    red_cols = set(red_total_cols or [])
    grid_cols = ''.join(f'<w:gridCol w:w="{w}"/>' for w in col_widths)
    tr_list = []
    hdr_cells = ''.join(
        _w_tc(h, col_widths[i], align="center", bold=True, sz_pt=sz_pt)
        for i, h in enumerate(headers)
    )
    tr_list.append(f'<w:tr><w:trPr><w:tblHeader/></w:trPr>{hdr_cells}</w:tr>')
    for r_idx, row in enumerate(rows):
        is_total = (r_idx == len(rows) - 1 and str(row[0]).strip().upper().startswith('TỔNG'))
        cells = []
        for i in range(len(headers)):
            col_color = "DC2626" if (is_total and i in red_cols) else None
            cells.append(_w_tc(
                row[i],
                col_widths[i],
                align=alignments[i] if i < len(alignments) else 'center',
                bold=is_total or (i == 0) or (i == len(headers) - 1 and headers[i].upper() == 'TỔNG'),
                sz_pt=sz_pt,
                color=col_color,
            ))
        tr_list.append(f'<w:tr>{"".join(cells)}</w:tr>')
    total_w = sum(col_widths)
    return (
        '<w:tbl>'
        f'<w:tblPr><w:tblW w:w="{total_w}" w:type="dxa"/><w:jc w:val="center"/></w:tblPr>'
        f'<w:tblGrid>{grid_cols}</w:tblGrid>'
        f'{"".join(tr_list)}'
        '</w:tbl>'
    )


def _w_p_underlined_bar(text, sz_pt=12, bold=True, indent_lr=950):
    """Đoạn văn bản căn giữa không bị xuống dòng + đường gạch chân liền nét chuẩn NĐ 30/2020/NĐ-CP ngay bên dưới."""
    text_p = _w_p(text, align="center", sz_pt=sz_pt, bold=bold, before=0, after=20, line=240)
    line_p = (
        '<w:p><w:pPr>'
        '<w:jc w:val="center"/>'
        f'<w:ind w:left="{indent_lr}" w:right="{indent_lr}"/>'
        '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>'
        '<w:spacing w:before="0" w:after="40" w:line="40" w:lineRule="exact"/>'
        '</w:pPr>'
        '<w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:t></w:t></w:r>'
        '</w:p>'
    )
    return text_p + line_p


def _build_cslt_header():
    """Header hành chính 2 dòng đúng nguyên mẫu Phòng Quản trị Thiết bị (CSLT), có đường gạch chân liền nét dưới đơn vị & tiêu ngữ."""
    no_bdr = '<w:tcBorders><w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/><w:right w:val="none"/></w:tcBorders>'
    return (
        '<w:tbl><w:tblPr><w:tblW w:w="9355" w:type="dxa"/><w:jc w:val="center"/></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="4555"/><w:gridCol w:w="4800"/></w:tblGrid>'
        '<w:tr>'
        f'<w:tc><w:tcPr><w:tcW w:w="4555" w:type="dxa"/>{no_bdr}</w:tcPr>'
        f'{_w_p("TRƯỜNG ĐẠI HỌC KHOA HỌC TỰ NHIÊN", align="center", sz_pt=11.5, bold=False, before=0, after=20, line=240)}'
        '</w:tc>'
        f'<w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/>{no_bdr}</w:tcPr>'
        f'{_w_p("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", align="center", sz_pt=11.5, bold=True, before=0, after=20, line=240)}'
        '</w:tc>'
        '</w:tr>'
        '<w:tr>'
        f'<w:tc><w:tcPr><w:tcW w:w="4555" w:type="dxa"/>{no_bdr}</w:tcPr>'
        f'{_w_p_underlined_bar("PHÒNG QUẢN TRỊ THIẾT BỊ (CSLT)", sz_pt=11.5, bold=True, indent_lr=850)}'
        '</w:tc>'
        f'<w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/>{no_bdr}</w:tcPr>'
        f'{_w_p_underlined_bar("Độc lập - Tự do - Hạnh phúc", sz_pt=12, bold=True, indent_lr=950)}'
        '</w:tc>'
        '</w:tr></w:tbl>'
    )


def _pack_docx(body_parts):
    sect_pr = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<w:body>{"".join(body_parts)}{sect_pr}</w:body></w:document>'
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', content_types_xml)
        zf.writestr('_rels/.rels', rels_xml)
        zf.writestr('word/_rels/document.xml.rels', doc_rels_xml)
        zf.writestr('word/document.xml', document_xml)
    buf.seek(0)
    return buf


# =====================================================================
# LOGIC TÍNH TOÁN & LỌC LỊCH NGẮN HẠN (KHÔNG TRÀN 24/24 CA/TUẦN)
# =====================================================================

def _norm_room(raw):
    return str(raw or '').replace('Phòng ', '').replace('P.', '').strip()


def is_short_term_schedule(row_dict):
    """Nhận diện lịch thi / mượn phòng ngắn hạn (1 ngày / 1 tuần) để KHÔNG tính tràn vào tần suất TKB 24/24."""
    s_type = str(row_dict.get('schedule_type') or 'study').strip().lower()
    if s_type == 'exam':
        return True
    try:
        nw = int(row_dict.get('num_weeks') or 15)
        if nw <= 1:
            return True
    except (ValueError, TypeError):
        pass
    cls = str(row_dict.get('class_code') or '').strip().upper()
    if cls in ('PHÒNG THI', 'MƯỢN PHÒNG'):
        return True
    return False


def _in_date_range(raw_val, d_start, d_end):
    if not d_start and not d_end:
        return True
    dt = parse_report_date(raw_val)
    if not dt:
        return True
    if d_start and dt < d_start:
        return False
    if d_end and dt > d_end:
        return False
    return True


def _fmt_pct_vn(val):
    return f"{val:.2f}".replace('.', ',')


def compute_live_semester_data(from_date='', to_date=''):
    """Tính toàn bộ số liệu TKB chính khóa (đã loại lịch thi ngắn hạn) & vận hành hệ thống hiện tại."""
    d_start = parse_report_date(from_date)
    d_end = parse_report_date(to_date)

    conn = database.get_db_connection()
    ca_cfg = get_ca_time_config_from_db(conn)
    all_schedules = [dict(r) for r in conn.execute("SELECT * FROM schedules ORDER BY room ASC, day_of_week ASC, start_period ASC").fetchall()]
    all_bookings = [dict(r) for r in conn.execute("SELECT * FROM booking_requests ORDER BY id DESC").fetchall()]
    all_cancels = [dict(r) for r in conn.execute("SELECT * FROM cancellations ORDER BY id DESC").fetchall()]
    all_issues = [dict(r) for r in conn.execute("SELECT * FROM issue_reports ORDER BY id DESC").fetchall()]
    try:
        usage_rows = [dict(r) for r in conn.execute("SELECT * FROM room_usage_logs").fetchall()]
    except Exception:
        usage_rows = []
    conn.close()

    # 1. Tần suất TKB chính khóa (CHỈ tính lớp lặp theo tuần, loại lịch thi/mượn ngắn hạn)
    room_ca = {r: 0 for r in ROOMS_LIST}
    room_ended_early = {r: 0 for r in ROOMS_LIST}
    dept_room = {}     # dept -> {r: ca}
    dept_session = {}  # dept -> {'2_S': ca, '2_C': ca, ..., '7_C': ca}
    dept_total = {}    # dept -> ca
    short_term_exam_in_tkb = 0

    for row in all_schedules:
        if is_short_term_schedule(row):
            if str(row.get('schedule_type') or '').lower() == 'exam' or str(row.get('class_code') or '').upper() == 'PHÒNG THI':
                short_term_exam_in_tkb += 1
            continue

        r_code = _norm_room(row.get('room'))
        if r_code not in room_ca:
            continue
        if int(row.get('is_ended_early') or 0) == 1:
            room_ended_early[r_code] += 1

        cas = get_schedule_ca_slots(row.get('start_period'), row.get('end_period'))
        m_ca = sum(1 for c in cas if c in (1, 2))
        a_ca = sum(1 for c in cas if c in (3, 4))
        tot_ca = len(cas)
        dow = int(row.get('day_of_week') or 2)
        if dow < 2 or dow > 7:
            dow = 2

        room_ca[r_code] += tot_ca
        dept = (row.get('department') or 'Khác').strip()
        if dept not in dept_room:
            dept_room[dept] = {rm: 0 for rm in ROOMS_LIST}
            dept_session[dept] = {f"{d}_{s}": 0 for d in range(2, 8) for s in ('S', 'C')}
            dept_total[dept] = 0
        dept_room[dept][r_code] += tot_ca
        dept_session[dept][f"{dow}_S"] += m_ca
        dept_session[dept][f"{dow}_C"] += a_ca
        dept_total[dept] += tot_ca

    # Đảm bảo từng phòng không vượt quá 24 ca thiết kế khi tính số ca trống
    room_free = {r: max(0, MAX_CA_PER_ROOM_WEEK - room_ca[r]) for r in ROOMS_LIST}
    total_ca = sum(room_ca.values())
    total_free = sum(room_free.values())
    util_rate = round((total_ca / MAX_CA_SYSTEM_WEEK) * 100, 2) if MAX_CA_SYSTEM_WEEK else 0.0
    free_rate = round(max(0.0, 100.0 - util_rate), 2)

    # 2. Số liệu vận hành hệ thống (Đăng ký Học/Thi, Báo vắng, Hỗ trợ kỹ thuật)
    bookings = [b for b in all_bookings if _in_date_range(b.get('study_period') or b.get('created_at'), d_start, d_end)]
    cancels = [c for c in all_cancels if _in_date_range(c.get('cancel_date') or c.get('created_at'), d_start, d_end)]
    issues = [i for i in all_issues if _in_date_range(i.get('created_at'), d_start, d_end)]

    ops = {
        'bk_study_total': 0, 'bk_study_ok': 0,
        'bk_exam_total': 0, 'bk_exam_ok': 0,
        'cancel_total': len(cancels),
        'cancel_ok': sum(1 for c in cancels if c.get('status') == 'Approved'),
        'issue_total': len(issues),
        'issue_done': sum(1 for i in issues if i.get('status') in ('Resolved', 'Approved')),
        'issue_hw': 0, 'issue_sw': 0, 'issue_net': 0, 'issue_exam_net': 0, 'issue_other': 0,
        'short_term_exam_in_tkb': short_term_exam_in_tkb,
        'room_ops': {r: {'bk_ok': 0, 'exam_ok': 0, 'cancel': 0, 'issue': 0, 'pc_avg': None, 'pc_pct': None} for r in ROOMS_LIST},
    }

    for b in bookings:
        is_exam = 'thi' in str(b.get('purpose') or '').lower()
        r = _norm_room(b.get('room'))
        if is_exam:
            ops['bk_exam_total'] += 1
            if b.get('status') == 'Approved':
                ops['bk_exam_ok'] += 1
                if r in ops['room_ops']:
                    ops['room_ops'][r]['exam_ok'] += 1
        else:
            ops['bk_study_total'] += 1
            if b.get('status') == 'Approved':
                ops['bk_study_ok'] += 1
                if r in ops['room_ops']:
                    ops['room_ops'][r]['bk_ok'] += 1

    for c in cancels:
        r = _norm_room(c.get('room'))
        if r in ops['room_ops']:
            ops['room_ops'][r]['cancel'] += 1

    for i in issues:
        r = _norm_room(i.get('room'))
        if r in ops['room_ops']:
            ops['room_ops'][r]['issue'] += 1
        cat = str(i.get('issue_category') or '').lower()
        if 'công tác thi' in cat or 'ngắt/mở' in cat:
            ops['issue_exam_net'] += 1
        elif 'mạng' in cat or 'internet' in cat:
            ops['issue_net'] += 1
        elif 'phần mềm' in cat:
            ops['issue_sw'] += 1
        elif 'phần cứng' in cat:
            ops['issue_hw'] += 1
        else:
            ops['issue_other'] += 1

    # Dữ liệu PC thực tế từ Router Monitor
    pc_samples = {r: [] for r in ROOMS_LIST}
    for u in usage_rows:
        if not _in_date_range(u.get('log_date'), d_start, d_end):
            continue
        subj = str(u.get('subject_name') or '').strip()
        if not subj or subj.lower().startswith('không có lịch'):
            continue
        r = _norm_room(u.get('room'))
        if r in pc_samples:
            pc_samples[r].append(int(u.get('peak_pc_online') or u.get('pc_online') or 0))

    for r in ROOMS_LIST:
        if pc_samples[r]:
            avg_pc = round(sum(pc_samples[r]) / len(pc_samples[r]), 1)
            ops['room_ops'][r]['pc_avg'] = avg_pc
            ops['room_ops'][r]['pc_pct'] = round(min(100.0, (avg_pc / 40.0) * 100), 1)

    return {
        'ca_cfg': {str(k): v for k, v in ca_cfg.items()},
        'room_ca': room_ca,
        'room_free': room_free,
        'room_ended_early': room_ended_early,
        'dept_room': dept_room,
        'dept_session': dept_session,
        'dept_total': dept_total,
        'total_ca': total_ca,
        'total_free': total_free,
        'util_rate': util_rate,
        'free_rate': free_rate,
        'ops': ops,
        'from_date': from_date,
        'to_date': to_date,
    }


# =====================================================================
# CƠ CHẾ CHỐT SỔ HỌC KỲ (SEMESTER SNAPSHOT)
# =====================================================================

def capture_semester_snapshot(academic_year, semester_key, saved_by='Admin', from_date='', to_date=''):
    """Lưu bản chốt sổ số liệu HK1 hoặc HK2 vào bảng semester_snapshots."""
    ay = (academic_year or '2026-2027').strip()
    sk = 'HK2' if str(semester_key or '').strip().upper() in ('HK2', 'HKII', '2') else 'HK1'
    payload = compute_live_semester_data(from_date=from_date, to_date=to_date)
    now_str = get_vn_now_str('%H:%M %d/%m/%Y')
    conn = database.get_db_connection()
    conn.execute('''
        INSERT INTO semester_snapshots (academic_year, semester_key, snapshot_json, saved_by, saved_at)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(academic_year, semester_key)
        DO UPDATE SET snapshot_json = excluded.snapshot_json,
                      saved_by = excluded.saved_by,
                      saved_at = excluded.saved_at
    ''', (ay, sk, json.dumps(payload, ensure_ascii=False), saved_by, now_str))
    conn.commit()
    conn.close()
    return {'academic_year': ay, 'semester_key': sk, 'saved_at': now_str, 'total_ca': payload['total_ca'], 'util_rate': payload['util_rate']}


def get_semester_snapshot(academic_year, semester_key):
    ay = (academic_year or '2026-2027').strip()
    sk = 'HK2' if str(semester_key or '').strip().upper() in ('HK2', 'HKII', '2') else 'HK1'
    conn = database.get_db_connection()
    row = conn.execute(
        "SELECT snapshot_json, saved_by, saved_at FROM semester_snapshots WHERE academic_year = ? AND semester_key = ?",
        (ay, sk)
    ).fetchone()
    conn.close()
    if not row:
        return None
    try:
        data = json.loads(row['snapshot_json'])
        data['_saved_at'] = row['saved_at']
        data['_saved_by'] = row['saved_by']
        return data
    except Exception:
        return None


def list_semester_snapshots():
    conn = database.get_db_connection()
    try:
        rows = conn.execute(
            "SELECT academic_year, semester_key, saved_by, saved_at, snapshot_json FROM semester_snapshots ORDER BY academic_year DESC, semester_key ASC"
        ).fetchall()
    except Exception:
        rows = []
    conn.close()
    out = {}
    for r in rows:
        ay = r['academic_year']
        sk = r['semester_key']
        try:
            d = json.loads(r['snapshot_json'])
            summary = f"{d.get('total_ca', 0)}/192 ca ({_fmt_pct_vn(float(d.get('util_rate', 0)))}%)"
        except Exception:
            summary = ""
        out.setdefault(ay, {})[sk] = {
            'saved_at': r['saved_at'],
            'saved_by': r['saved_by'],
            'summary': summary,
        }
    return out


# =====================================================================
# CÁC KHỐI BẢNG DÙNG CHUNG (ĐÚNG FORMAT 2 MẪU GỐC PHÒNG QTTB - CSLT)
# =====================================================================

def _section_1_1_parts(ca_cfg):
    """Mục 1.1 Quy mô lớp học + Bảng 8 phòng + Bảng khung giờ 4 ca."""
    room_info_rows = [
        [str(idx), f"Phòng máy tính {r}", "40+1", "Dell Optiplex Plus", "Máy vận hành ổn định"]
        for idx, r in enumerate(ROOMS_LIST, 1)
    ]
    tbl_info = _w_simple_table(
        headers=["Stt", "Tên phòng", "Số lượng máy tính", "Model", "Độ ổn định"],
        rows=room_info_rows,
        col_widths=[650, 2100, 1500, 2300, 2805],
        alignments=['center', 'center', 'center', 'center', 'center'],
        sz_pt=11,
    )
    c1 = ca_cfg.get('1', {'start': '07:40', 'end': '09:50'})
    c2 = ca_cfg.get('2', {'start': '09:50', 'end': '12:00'})
    c3 = ca_cfg.get('3', {'start': '12:40', 'end': '14:50'})
    c4 = ca_cfg.get('4', {'start': '14:50', 'end': '17:00'})
    tbl_time = _w_simple_table(
        headers=["Tiết 1", "Tiết 3.5", "Tiết 6", "Tiết 8.5"],
        rows=[[f"{c1['start']}-{c1['end']}", f"{c2['start']}-{c2['end']}", f"{c3['start']}-{c3['end']}", f"{c4['start']}-{c4['end']}"]],
        col_widths=[2338, 2339, 2339, 2339],
        alignments=['center', 'center', 'center', 'center'],
        sz_pt=11,
    )
    return [
        _w_p("1.1 Quy mô lớp học:", bold=True, sz_pt=13, before=120, after=60, first_line=420),
        _w_p(
            "Hiện tại, cơ sở 02 có 8 phòng thực hành máy tính do phòng Quản trị Thiết bị quản lí được bố trí tại tầng 5 và tầng 6 tòa nhà B4.2. "
            "Tất cả các phòng máy tính đã được nâng cấp với các bộ máy tính mới, cùng với các phần mềm học tập từ cơ bản đến nâng cao, "
            "hệ thống mạng LAN và Wi-Fi, bàn ghế và máy lạnh, đảm bảo đáp ứng đầy đủ nhu cầu giảng dạy và học tập.",
            align="both", sz_pt=13, first_line=420,
        ),
        _w_p("Thông tin và vị trí các phòng máy tính như sau:", align="left", sz_pt=13, first_line=420, after=80),
        tbl_info,
        _w_p("Tại cơ sở 02, phòng máy tính đang khai thác các tiết học cụ thể như sau:", align="left", sz_pt=13, before=140, after=80, first_line=420),
        tbl_time,
        _w_p(
            "Mỗi ca học tại phòng máy tính có 2,5 tiết. Một ngày có 4 ca học, trong tuần sẽ có tối đa 24 ca học và tổng 8 phòng máy sẽ cung cấp tối đa 192 ca.",
            align="both", sz_pt=13, before=100, after=100, first_line=420,
        ),
    ]


def _build_dept_room_table(data):
    """Bảng Ma trận Đơn vị × 8 phòng × TỔNG (đúng Bảng 2/3 mẫu gốc)."""
    depts = sorted(data['dept_total'].keys(), key=lambda d: (-data['dept_total'][d], d))
    rows = []
    col_sums = {r: 0 for r in ROOMS_LIST}
    for d in depts:
        r_vals = []
        for r in ROOMS_LIST:
            v = int(data['dept_room'].get(d, {}).get(r, 0))
            col_sums[r] += v
            r_vals.append(str(v) if v > 0 else "")
        rows.append([d] + r_vals + [str(data['dept_total'][d])])
    if not rows:
        rows.append(["Chưa có dữ liệu"] + [""] * len(ROOMS_LIST) + ["0"])
    rows.append(["TỔNG"] + [str(col_sums[r]) for r in ROOMS_LIST] + [str(data['total_ca'])])
    return _w_simple_table(
        headers=["Đơn vị"] + ROOMS_LIST + ["TỔNG"],
        rows=rows,
        col_widths=[1855] + [810] * 8 + [1020],
        alignments=['left'] + ['center'] * 9,
        sz_pt=10.5,
        red_total_cols=[9],
    )


def _build_dept_session_table(data):
    """Bảng Ma trận Đơn vị × Thứ 2..Thứ 7 (S / C) × TỔNG (đúng Bảng 4/5 mẫu gốc, có merge header 2 dòng)."""
    depts = sorted(data['dept_total'].keys(), key=lambda d: (-data['dept_total'][d], d))
    col_widths = [1715] + [555] * 12 + [980]
    grid_cols = ''.join(f'<w:gridCol w:w="{w}"/>' for w in col_widths)

    # Hàng header 1: Đơn vị (vMerge) | Thứ 2..Thứ 7 (gridSpan=2) | TỔNG (vMerge)
    h1 = [_w_tc("Đơn vị", col_widths[0], bold=True, sz_pt=10, vmerge='restart')]
    for idx, d in enumerate(range(2, 8)):
        h1.append(_w_tc(f"Thứ {d}", col_widths[1 + idx * 2] + col_widths[2 + idx * 2], bold=True, sz_pt=10, grid_span=2))
    h1.append(_w_tc("TỔNG", col_widths[-1], bold=True, sz_pt=10, vmerge='restart'))

    # Hàng header 2: continue | S | C | ... | continue
    h2 = [_w_tc("", col_widths[0], sz_pt=10, vmerge='continue')]
    for idx in range(6):
        h2.append(_w_tc("S", col_widths[1 + idx * 2], bold=True, sz_pt=10))
        h2.append(_w_tc("C", col_widths[2 + idx * 2], bold=True, sz_pt=10))
    h2.append(_w_tc("", col_widths[-1], sz_pt=10, vmerge='continue'))

    trs = [
        f'<w:tr><w:trPr><w:tblHeader/></w:trPr>{"".join(h1)}</w:tr>',
        f'<w:tr><w:trPr><w:tblHeader/></w:trPr>{"".join(h2)}</w:tr>',
    ]

    col_sums = [0] * 12
    for d in depts:
        cells = [_w_tc(d, col_widths[0], align='left', bold=True, sz_pt=10)]
        sm = data['dept_session'].get(d, {})
        ci = 0
        for dow in range(2, 8):
            for ses in ('S', 'C'):
                v = int(sm.get(f"{dow}_{ses}", 0))
                col_sums[ci] += v
                cells.append(_w_tc(str(v) if v > 0 else "", col_widths[1 + ci], sz_pt=10))
                ci += 1
        cells.append(_w_tc(str(data['dept_total'][d]), col_widths[-1], bold=True, sz_pt=10))
        trs.append(f'<w:tr>{"".join(cells)}</w:tr>')

    tot_cells = [_w_tc("TỔNG", col_widths[0], bold=True, sz_pt=10, color="DC2626")]
    for ci, sv in enumerate(col_sums):
        tot_cells.append(_w_tc(str(sv), col_widths[1 + ci], bold=True, sz_pt=10))
    tot_cells.append(_w_tc(str(data['total_ca']), col_widths[-1], bold=True, sz_pt=10, color="DC2626"))
    trs.append(f'<w:tr>{"".join(tot_cells)}</w:tr>')

    return (
        '<w:tbl>'
        f'<w:tblPr><w:tblW w:w="{sum(col_widths)}" w:type="dxa"/><w:jc w:val="center"/></w:tblPr>'
        f'<w:tblGrid>{grid_cols}</w:tblGrid>'
        f'{"".join(trs)}'
        '</w:tbl>'
    )


def _build_ops_section_parts(data, sem_label, tbl_start_num=6):
    """Mục 2.3 Bổ sung số liệu vận hành Hệ thống Quản lý Phòng máy (cho Báo cáo Cuối kỳ)."""
    ops = data['ops']
    st_pct = _fmt_pct_vn((ops['bk_study_ok'] / ops['bk_study_total'] * 100) if ops['bk_study_total'] else 100.0)
    ex_pct = _fmt_pct_vn((ops['bk_exam_ok'] / ops['bk_exam_total'] * 100) if ops['bk_exam_total'] else 100.0)
    ca_pct = _fmt_pct_vn((ops['cancel_ok'] / ops['cancel_total'] * 100) if ops['cancel_total'] else 100.0)
    is_pct = _fmt_pct_vn((ops['issue_done'] / ops['issue_total'] * 100) if ops['issue_total'] else 100.0)

    ops_rows = [
        ["Đăng ký phòng Học / Học bù", str(ops['bk_study_total']), str(ops['bk_study_ok']), str(ops['bk_study_total'] - ops['bk_study_ok']), f"{st_pct}%"],
        ["Đăng ký phòng Thi (ngắn hạn)", str(ops['bk_exam_total']), str(ops['bk_exam_ok']), str(ops['bk_exam_total'] - ops['bk_exam_ok']), f"{ex_pct}%"],
        ["Giảng viên Báo vắng", str(ops['cancel_total']), str(ops['cancel_ok']), str(ops['cancel_total'] - ops['cancel_ok']), f"{ca_pct}%"],
        [
            f"Hỗ trợ kỹ thuật (Phần cứng: {ops['issue_hw']}, Phần mềm: {ops['issue_sw']}, Mất mạng: {ops['issue_net']}, Hỗ trợ thi Ngắt/Mở Internet: {ops['issue_exam_net']}, Khác: {ops['issue_other']})",
            str(ops['issue_total']), str(ops['issue_done']), str(ops['issue_total'] - ops['issue_done']), f"{is_pct}%",
        ],
    ]
    tbl_ops = _w_simple_table(
        headers=["Hạng mục vận hành hệ thống", "Tổng tiếp nhận", "Đã duyệt / Xong", "Chưa xử lý / Từ chối", "Tỷ lệ (%)"],
        rows=ops_rows,
        col_widths=[3955, 1300, 1400, 1500, 1200],
        alignments=['left', 'center', 'center', 'center', 'center'],
        sz_pt=10.5,
    )

    comp_rows = []
    pc_rates = []
    for r in ROOMS_LIST:
        ro = ops['room_ops'].get(r, {})
        pc_txt = f"{ro['pc_avg']} PC ({ro['pc_pct']}%)" if ro.get('pc_avg') is not None else "Chưa có log"
        if ro.get('pc_pct') is not None:
            pc_rates.append(ro['pc_pct'])
        comp_rows.append([
            r,
            f"{data['room_ca'].get(r, 0)}/{MAX_CA_PER_ROOM_WEEK}",
            f"+{ro.get('exam_ok', 0)} thi / +{ro.get('bk_ok', 0)} bù",
            str(ro.get('cancel', 0)),
            str(ro.get('issue', 0)),
            pc_txt,
        ])
    sys_pc = f"{round(sum(pc_rates)/len(pc_rates), 1)}%" if pc_rates else "Chưa có log"
    comp_rows.append([
        "TỔNG",
        f"{data['total_ca']}/{MAX_CA_SYSTEM_WEEK}",
        f"+{ops['bk_exam_ok']} thi / +{ops['bk_study_ok']} bù",
        str(ops['cancel_total']),
        str(ops['issue_total']),
        sys_pc,
    ])
    tbl_comp = _w_simple_table(
        headers=["Phòng", "TKB chính khóa", "Ca mượn duyệt (ngắn hạn)", "Báo vắng", "Hỗ trợ KT", "PC thực tế (TB/40)"],
        rows=comp_rows,
        col_widths=[850, 1500, 2100, 1050, 1050, 2805],
        alignments=['center', 'center', 'center', 'center', 'center', 'center'],
        sz_pt=10.5,
        red_total_cols=[0, 1],
    )

    return [
        _w_p(f"2.3 Tổng hợp số liệu vận hành Hệ thống Quản lý Phòng máy {sem_label}:", bold=True, sz_pt=13, before=140, after=60, first_line=420),
        _w_p(f"Bảng {tbl_start_num}: Tổng hợp tiếp nhận và xử lý yêu cầu trên Hệ thống Quản lý Phòng máy", align="center", bold=True, sz_pt=12, before=60, after=60),
        tbl_ops,
        _w_p(f"Bảng {tbl_start_num + 1}: Đánh giá vận hành và tần suất sử dụng thực tế từng phòng {sem_label}", align="center", bold=True, sz_pt=12, before=120, after=60),
        tbl_comp,
    ]


# =====================================================================
# 1 & 3. BÁO CÁO ĐẦU HỌC KỲ (HK1 / HK2) — ĐÚNG MẪU 1 CSLT
# =====================================================================

def build_start_semester_word_report(academic_year='2026-2027', semester_key='HK1', **_ignored):
    today = get_vn_today()
    ay = (academic_year or '2026-2027').strip()
    sk = 'HK2' if str(semester_key or '').strip().upper() in ('HK2', 'HKII', '2') else 'HK1'
    sem_roman = 'HKII' if sk == 'HK2' else 'HKI'
    sem_full = 'Học kỳ II' if sk == 'HK2' else 'Học kỳ I'

    data = compute_live_semester_data()

    # Bảng 1: Thống kê sử dụng 8 phòng
    b1_rows = [[r, f"{data['room_ca'][r]}/{MAX_CA_PER_ROOM_WEEK}", str(data['room_free'][r])] for r in ROOMS_LIST]
    b1_rows.append(["TỔNG", f"{data['total_ca']}/{MAX_CA_SYSTEM_WEEK}", str(data['total_free'])])
    tbl_1 = _w_simple_table(
        headers=["Phòng", "Tổng số ca/tuần", "Số ca trống"],
        rows=b1_rows,
        col_widths=[2755, 3600, 3000],
        red_total_cols=[1, 2],
    )

    tbl_2 = _build_dept_room_table(data)
    tbl_3 = _build_dept_session_table(data)

    # Bảng 4: Tổng kết tỷ lệ khai thác và dư địa
    tbl_4 = _w_simple_table(
        headers=["Chỉ số", f"{sem_full} {ay}"],
        rows=[
            ["Tổng số ca sử dụng", str(data['total_ca'])],
            ["Tỷ lệ khai thác", f"{_fmt_pct_vn(data['util_rate'])}%"],
            ["Tỷ lệ ca trống", f"{_fmt_pct_vn(data['free_rate'])}%"],
        ],
        col_widths=[4677, 4678],
        alignments=['left', 'center'],
    )

    # Bảng 5: Đơn vị sử dụng chủ lực
    depts = sorted(data['dept_total'].keys(), key=lambda d: (-data['dept_total'][d], d))
    b5_rows = []
    for d in depts:
        share = round((data['dept_total'][d] / data['total_ca']) * 100, 2) if data['total_ca'] else 0.0
        b5_rows.append([d, str(data['dept_total'][d]), _fmt_pct_vn(share)])
    if not b5_rows:
        b5_rows.append(["Chưa có dữ liệu", "0", "0,00"])
    tbl_5 = _w_simple_table(
        headers=["Đơn vị", "Tổng số ca/tuần", "Tỷ trọng sử dụng (%)"],
        rows=b5_rows,
        col_widths=[4555, 2400, 2400],
        alignments=['left', 'center', 'center'],
    )

    body = [
        _build_cslt_header(),
        _w_p(f"TP. Hồ Chí Minh, ngày {today.day:02d} tháng {today.month:02d} năm {today.year}", align="right", sz_pt=12.5, italic=True, before=180, after=240),
        _w_p("BÁO CÁO", align="center", sz_pt=16, bold=True, before=0, after=60),
        _w_p(f"Tần suất khai thác phòng máy tính {sem_roman} năm học {ay}", align="center", sz_pt=13, bold=True, before=0, after=40),
        _w_p("(tại cơ sở 02)", align="center", sz_pt=12.5, bold=True, before=0, after=180),

        _w_p(f"1. Tình hình khai thác phòng máy tính cơ sở 2 {sem_roman} năm học {ay}", bold=True, sz_pt=13, before=100, after=60),
        *_section_1_1_parts(data['ca_cfg']),

        _w_p("1.2 Về thực tế tần suất sử dụng phòng máy tính:", bold=True, sz_pt=13, before=120, after=60, first_line=420),
        _w_p("Lịch học phân bố mỗi tại phòng máy tính (chỉ tính lịch chính khóa theo TKB):", sz_pt=13, first_line=420, after=40),
        _w_p(f"Bảng 1: Thống kê sử dụng phòng máy tính {sem_roman} năm học {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_1,

        _w_p("Số ca phân bố theo các phòng máy tính của mỗi đơn vị:", sz_pt=13, before=140, after=40, first_line=420),
        _w_p(f"Bảng 2: Thống kê sử dụng phòng máy tính {sem_full} {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_2,

        _w_p("Số ca phân bố theo buổi của mỗi đơn vị:", sz_pt=13, before=140, after=40, first_line=420),
        _w_p(f"Bảng 3: Thống kê sử dụng phòng máy tính theo buổi {sem_full} {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_3,

        _w_p(f"2. Tổng hợp và phân tích về tình trạng sử dụng phòng máy tính {sem_roman} năm học {ay} dựa vào các thống kê trên:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("2.1 Phân tích thực trạng khai thác và dư địa:", bold=True, sz_pt=13, before=80, after=60, first_line=420),
        _w_p(f"Bảng 4: Tổng kết tỷ lệ khai thác và dư địa của phòng máy tính {sem_roman} năm học {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_4,
        _w_p(
            f"Ở {sem_full} năm học {ay}, tổng số ca sử dụng theo TKB đạt {data['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca (tỷ lệ khai thác đạt {_fmt_pct_vn(data['util_rate'])}%). "
            f"Hiện tại toàn bộ 8 phòng còn dư {data['total_free']} ca trống mỗi tuần ({_fmt_pct_vn(data['free_rate'])}%).",
            align="both", sz_pt=13, before=80, after=100, first_line=420, bold_prefix="Nhận xét: ",
        ),

        _w_p("2.2 Đơn vị sử dụng chủ lực:", bold=True, sz_pt=13, before=80, after=60, first_line=420),
        _w_p(f"Dưới đây là bảng tổng hợp các đơn vị sử dụng phòng máy tính {sem_full} năm học {ay}:", sz_pt=13, first_line=420, after=40),
        _w_p(f"Bảng 5: Tổng kết số ca của mỗi đơn vị trong {sem_full} năm học {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_5,

        _w_p("3. Thuận lợi và khó khăn:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("3.1 Thuận lợi:", bold=True, sz_pt=13, first_line=420, after=40),
        _w_p("- Hệ thống phòng máy tính đã được nâng cấp đồng bộ, hạ tầng mạng (LAN, Wi-Fi) ổn định, đáp ứng tốt các yêu cầu học thuật hiện đại.", align="both", sz_pt=13, first_line=420),
        _w_p("- Nhìn chung lịch học thực hành phân bố bước đầu đã có sự điều phối từ phòng Đào tạo và phòng Quản trị Thiết bị.", align="both", sz_pt=13, first_line=420),

        _w_p("3.2 Khó khăn:", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Cường độ sử dụng phòng máy tính tập trung cao ở một số khung giờ và các ngày giữa tuần.", align="both", sz_pt=13, first_line=420, bold_prefix="- Tình trạng mất cân đối phân bổ lịch học: "),
        _w_p(f"Khi tỷ lệ khai thác đạt {_fmt_pct_vn(data['util_rate'])}%, quỹ phòng trống dự phòng bị thu hẹp ({data['total_free']} ca/tuần), có thể gây khó khăn trong việc điều chuyển lớp nếu phát sinh sự cố đột xuất.", align="both", sz_pt=13, first_line=420, bold_prefix="- Rủi ro gián đoạn khi không gian dự phòng ít: "),
        _w_p("Tình trạng các đơn vị sử dụng đăng ký sát tuần học bắt đầu môn thực hành gây khó khăn trong việc chuẩn bị thiết bị và cài đặt phần mềm chuyên ngành.", align="both", sz_pt=13, first_line=420, bold_prefix="- Bất cập trong quy trình đăng ký và công tác triển khai kỹ thuật: "),

        _w_p("4. Kiến nghị:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("4.1 Siết chặt quy trình đăng ký và chuẩn hóa kỹ thuật:", bold=True, sz_pt=13, first_line=420, after=40),
        _w_p("Quy định tất cả các đơn vị phải gửi kế hoạch sử dụng phòng máy tính và danh mục phần mềm về Phòng Quản trị Thiết bị trước ít nhất 3 tuần bắt đầu môn học.", align="both", sz_pt=13, first_line=420, bold_prefix="- Thời hạn đăng ký bắt buộc: "),
        _w_p("Đối với các phần mềm mới, đơn vị đăng ký phải cung cấp bộ cài và giấy phép bản quyền hợp lệ trong lúc đăng ký sử dụng phòng.", align="both", sz_pt=13, first_line=420, bold_prefix="- Quy trình duyệt phần mềm: "),

        _w_p("4.2 Chiến lược phân bổ và khai thác tài nguyên (Tối ưu hóa):", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Đề xuất phối hợp với phòng Đào tạo cân đối hợp lý các học phần thực hành giữa các học kỳ nhằm giảm áp lực tập trung cục bộ.", align="both", sz_pt=13, first_line=420, bold_prefix="- Cân đối lại “Ca học” giữa 2 Học kỳ: "),

        _w_p("4.3 Khuyến nghị đối với các đơn vị sử dụng:", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Đề nghị các đơn vị chủ động khai thác tối đa công năng phòng máy của Khoa mình cho các học phần thực hành nhằm san sẻ áp lực chung.", align="both", sz_pt=13, first_line=420, bold_prefix="- Đối với các đơn vị đã có phòng máy tính nội bộ: "),
        _w_p("Đơn vị sử dụng cần chủ động cung cấp thông tin và phối hợp với Bộ phận Quản lý phòng máy trong thời gian sớm nhất có thể.", align="both", sz_pt=13, first_line=420, bold_prefix="- Đối với các phần mềm chuyên ngành đặc thù: "),

        _w_p("5. Kết luận:", bold=True, sz_pt=13, before=160, after=60),
        _w_p(
            f"- Trong {sem_full} năm học {ay}, với tỷ lệ lấp đầy đạt {_fmt_pct_vn(data['util_rate'])}% ({data['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca), "
            "Phòng Quản trị Thiết bị xác định các nhiệm vụ trọng tâm: (1) Chuẩn hóa quy trình đăng ký sử dụng phòng máy tính nhằm đảm bảo tính chủ động trong công tác kỹ thuật; "
            "(2) Tăng cường điều phối khai thác hiệu quả quỹ phòng trống; (3) Tối ưu hóa việc sử dụng các phòng máy phục vụ giảng dạy.",
            align="both", sz_pt=13, first_line=420,
        ),
        _w_p(
            f"Trên đây là báo cáo tình hình sử dụng phòng máy tính {sem_roman} năm học {ay} tại Cơ sở 2, kính báo cáo Ban Giám hiệu và các đơn vị liên quan xem xét, chỉ đạo.",
            align="both", sz_pt=13, before=100, first_line=420,
        ),
    ]
    return _pack_docx(body), f"BaoCao_Dau_{sk}_TKB_PhongMay_{ay}.docx"


# =====================================================================
# 2 & 4. BÁO CÁO CUỐI HỌC KỲ (HK1 / HK2) — TKB + VẬN HÀNH HỆ THỐNG
# =====================================================================

def build_end_semester_word_report(academic_year='2026-2027', semester_key='HK1', from_date='', to_date='', **_ignored):
    today = get_vn_today()
    ay = (academic_year or '2026-2027').strip()
    sk = 'HK2' if str(semester_key or '').strip().upper() in ('HK2', 'HKII', '2') else 'HK1'
    sem_roman = 'HKII' if sk == 'HK2' else 'HKI'
    sem_full = 'Học kỳ II' if sk == 'HK2' else 'Học kỳ I'

    data = compute_live_semester_data(from_date=from_date, to_date=to_date)

    b1_rows = [[r, f"{data['room_ca'][r]}/{MAX_CA_PER_ROOM_WEEK}", str(data['room_free'][r])] for r in ROOMS_LIST]
    b1_rows.append(["TỔNG", f"{data['total_ca']}/{MAX_CA_SYSTEM_WEEK}", str(data['total_free'])])
    tbl_1 = _w_simple_table(
        headers=["Phòng", "Tổng số ca/tuần", "Số ca trống"],
        rows=b1_rows,
        col_widths=[2755, 3600, 3000],
        red_total_cols=[1, 2],
    )
    tbl_2 = _build_dept_room_table(data)
    tbl_3 = _build_dept_session_table(data)
    tbl_4 = _w_simple_table(
        headers=["Chỉ số", f"{sem_full} {ay}"],
        rows=[
            ["Tổng số ca sử dụng (TKB chính khóa)", str(data['total_ca'])],
            ["Tỷ lệ khai thác", f"{_fmt_pct_vn(data['util_rate'])}%"],
            ["Tỷ lệ ca trống", f"{_fmt_pct_vn(data['free_rate'])}%"],
        ],
        col_widths=[4677, 4678],
        alignments=['left', 'center'],
    )
    depts = sorted(data['dept_total'].keys(), key=lambda d: (-data['dept_total'][d], d))
    b5_rows = [[d, str(data['dept_total'][d]), _fmt_pct_vn(round((data['dept_total'][d] / data['total_ca']) * 100, 2) if data['total_ca'] else 0.0)] for d in depts] or [["Chưa có dữ liệu", "0", "0,00"]]
    tbl_5 = _w_simple_table(
        headers=["Đơn vị", "Tổng số ca/tuần", "Tỷ trọng sử dụng (%)"],
        rows=b5_rows,
        col_widths=[4555, 2400, 2400],
        alignments=['left', 'center', 'center'],
    )

    ops = data['ops']
    body = [
        _build_cslt_header(),
        _w_p(f"TP. Hồ Chí Minh, ngày {today.day:02d} tháng {today.month:02d} năm {today.year}", align="right", sz_pt=12.5, italic=True, before=180, after=240),
        _w_p("BÁO CÁO", align="center", sz_pt=16, bold=True, before=0, after=60),
        _w_p(f"Tổng kết tình hình vận hành và tần suất khai thác phòng máy tính {sem_roman} năm học {ay}", align="center", sz_pt=13, bold=True, before=0, after=40),
        _w_p("(tại cơ sở 02)", align="center", sz_pt=12.5, bold=True, before=0, after=180),

        _w_p(f"1. Tình hình khai thác phòng máy tính cơ sở 2 {sem_roman} năm học {ay}", bold=True, sz_pt=13, before=100, after=60),
        *_section_1_1_parts(data['ca_cfg']),

        _w_p("1.2 Về thực tế tần suất sử dụng phòng máy tính:", bold=True, sz_pt=13, before=120, after=60, first_line=420),
        _w_p("Lịch học chính khóa phân bố tại mỗi phòng máy tính (các ca thi ngắn hạn 1 ngày được thống kê riêng tại Mục 2.3):", sz_pt=13, first_line=420, after=40),
        _w_p(f"Bảng 1: Thống kê sử dụng phòng máy tính {sem_roman} năm học {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_1,

        _w_p("Số ca phân bố theo các phòng máy tính của mỗi đơn vị:", sz_pt=13, before=140, after=40, first_line=420),
        _w_p(f"Bảng 2: Thống kê sử dụng phòng máy tính {sem_full} {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_2,

        _w_p("Số ca phân bố theo buổi của mỗi đơn vị:", sz_pt=13, before=140, after=40, first_line=420),
        _w_p(f"Bảng 3: Thống kê sử dụng phòng máy tính theo buổi {sem_full} {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_3,

        _w_p(f"2. Tổng hợp và phân tích tình trạng sử dụng và vận hành phòng máy tính {sem_roman} năm học {ay}:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("2.1 Phân tích thực trạng khai thác và dư địa:", bold=True, sz_pt=13, before=80, after=60, first_line=420),
        _w_p(f"Bảng 4: Tổng kết tỷ lệ khai thác và dư địa của phòng máy tính {sem_roman} năm học {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_4,
        _w_p(
            f"Kết thúc {sem_full} năm học {ay}, tần suất khai thác TKB chính khóa đạt {_fmt_pct_vn(data['util_rate'])}% ({data['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca/tuần, còn trống {data['total_free']} ca/tuần). "
            f"Bên cạnh đó, hệ thống đã phục vụ thêm {ops['bk_exam_ok']} ca thi ngắn hạn và {ops['bk_study_ok']} ca mượn học bù được duyệt.",
            align="both", sz_pt=13, before=80, after=100, first_line=420, bold_prefix="Nhận xét: ",
        ),

        _w_p("2.2 Đơn vị sử dụng chủ lực:", bold=True, sz_pt=13, before=80, after=60, first_line=420),
        _w_p(f"Bảng 5: Tổng kết số ca của mỗi đơn vị trong {sem_full} năm học {ay}", align="center", bold=True, sz_pt=12, after=60),
        tbl_5,

        *_build_ops_section_parts(data, f"{sem_roman} năm học {ay}", tbl_start_num=6),

        _w_p("3. Thuận lợi và khó khăn:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("3.1 Thuận lợi:", bold=True, sz_pt=13, first_line=420, after=40),
        _w_p("- Hệ thống phòng máy tính vận hành ổn định; việc áp dụng hệ thống quản lý phòng máy trực tuyến giúp tiếp nhận kịp thời các yêu cầu mượn phòng Học/Thi, báo vắng và hỗ trợ kỹ thuật.", align="both", sz_pt=13, first_line=420),
        _w_p("- Công tác điều phối lịch học, lịch thi và hỗ trợ ngắt/mở mạng phục vụ thi được phối hợp đồng bộ giữa các đơn vị và Phòng Quản trị Thiết bị.", align="both", sz_pt=13, first_line=420),

        _w_p("3.2 Khó khăn:", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Một số học phần đăng ký sát thời điểm học/thi hoặc thay đổi đột xuất gây áp lực trong công tác chuẩn bị phần mềm và kỹ thuật.", align="both", sz_pt=13, first_line=420, bold_prefix="- Bất cập trong quy trình đăng ký và triển khai kỹ thuật: "),
        _w_p(f"Trong kỳ phát sinh {ops['issue_total']} yêu cầu hỗ trợ kỹ thuật (trong đó {ops['issue_hw']} lỗi phần cứng, {ops['issue_exam_net']} yêu cầu hỗ trợ công tác thi) và {ops['cancel_total']} lượt báo vắng.", align="both", sz_pt=13, first_line=420, bold_prefix="- Áp lực bảo trì và vận hành: "),

        _w_p("4. Kiến nghị:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("4.1 Siết chặt quy trình đăng ký và chuẩn hóa kỹ thuật:", bold=True, sz_pt=13, first_line=420, after=40),
        _w_p("Các đơn vị gửi kế hoạch sử dụng phòng máy tính và danh mục phần mềm về Phòng Quản trị Thiết bị trước ít nhất 3 tuần bắt đầu môn học.", align="both", sz_pt=13, first_line=420, bold_prefix="- Thời hạn đăng ký bắt buộc: "),
        _w_p("4.2 Chiến lược phân bổ và khai thác tài nguyên (Tối ưu hóa):", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Phối hợp phòng Đào tạo rà soát lại các lớp có tần suất sử dụng máy tính thực tế thấp để điều phối hợp lý sang phòng lý thuyết ở học kỳ tiếp theo.", align="both", sz_pt=13, first_line=420, bold_prefix="- Tối ưu hóa công suất phòng máy: "),

        _w_p("5. Kết luận:", bold=True, sz_pt=13, before=160, after=60),
        _w_p(
            f"- Kết thúc {sem_full} năm học {ay}, 8 phòng máy tính Cơ sở 2 đã đáp ứng tốt nhu cầu giảng dạy ({data['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca TKB/tuần, đạt {_fmt_pct_vn(data['util_rate'])}%), "
            f"phục vụ {ops['bk_exam_ok']} ca thi ngắn hạn, {ops['bk_study_ok']} ca mượn học bù và xử lý {ops['issue_done']}/{ops['issue_total']} yêu cầu hỗ trợ kỹ thuật.",
            align="both", sz_pt=13, first_line=420,
        ),
        _w_p(
            f"Trên đây là báo cáo tổng kết tình hình vận hành và sử dụng phòng máy tính {sem_roman} năm học {ay} tại Cơ sở 2, kính báo cáo Ban Giám hiệu và các đơn vị liên quan xem xét, chỉ đạo.",
            align="both", sz_pt=13, before=100, first_line=420,
        ),
    ]
    return _pack_docx(body), f"BaoCao_Cuoi_{sk}_VanHanh_PhongMay_{ay}.docx"


# =====================================================================
# 5. BÁO CÁO TỔNG KẾT CẢ NĂM HỌC (HK1 + HK2) — ĐÚNG 100% MẪU 2 CSLT
# =====================================================================

def _empty_sem_data():
    return {
        'ca_cfg': {},
        'room_ca': {r: 0 for r in ROOMS_LIST},
        'room_free': {r: MAX_CA_PER_ROOM_WEEK for r in ROOMS_LIST},
        'room_ended_early': {r: 0 for r in ROOMS_LIST},
        'dept_room': {},
        'dept_session': {},
        'dept_total': {},
        'total_ca': 0,
        'total_free': MAX_CA_SYSTEM_WEEK,
        'util_rate': 0.0,
        'free_rate': 100.0,
        'ops': {
            'bk_study_total': 0, 'bk_study_ok': 0,
            'bk_exam_total': 0, 'bk_exam_ok': 0,
            'cancel_total': 0, 'cancel_ok': 0,
            'issue_total': 0, 'issue_done': 0,
            'issue_hw': 0, 'issue_sw': 0, 'issue_net': 0, 'issue_exam_net': 0, 'issue_other': 0,
            'room_ops': {r: {'bk_ok': 0, 'exam_ok': 0, 'cancel': 0, 'issue': 0, 'pc_avg': None, 'pc_pct': None} for r in ROOMS_LIST},
        },
    }


def build_annual_summary_word_report(academic_year='2026-2027'):
    """Xuất Báo cáo Tổng kết Cả năm học (HK1 + HK2) đúng 100% Mẫu 2 Phòng QTTB (CSLT)."""
    today = get_vn_today()
    ay = (academic_year or '2026-2027').strip()

    hk1 = get_semester_snapshot(ay, 'HK1')
    hk2 = get_semester_snapshot(ay, 'HK2')
    live = compute_live_semester_data()

    # Nếu chưa chốt HK1 nhưng có dữ liệu live và chưa chốt HK2 -> dùng live cho kỳ còn trống
    if hk1 is None and hk2 is None:
        hk1 = live
        hk2 = _empty_sem_data()
    elif hk1 is None:
        hk1 = _empty_sem_data()
    elif hk2 is None:
        hk2 = live

    ca_cfg = hk2.get('ca_cfg') or hk1.get('ca_cfg') or live.get('ca_cfg') or {}

    # Bảng 1: So sánh sử dụng 8 phòng ở 2 Học kỳ (Header 2 dòng có merge đúng Mẫu 2)
    w1 = [1355, 2000, 2000, 2000, 2000]
    g1 = ''.join(f'<w:gridCol w:w="{w}"/>' for w in w1)
    tr_h1 = (
        f'<w:tr><w:trPr><w:tblHeader/></w:trPr>'
        f'{_w_tc("Phòng", w1[0], bold=True, vmerge="restart")}'
        f'{_w_tc("Học kỳ 1", w1[1] + w1[2], bold=True, grid_span=2)}'
        f'{_w_tc("Học kỳ 2", w1[3] + w1[4], bold=True, grid_span=2)}'
        '</w:tr>'
    )
    tr_h2 = (
        f'<w:tr><w:trPr><w:tblHeader/></w:trPr>'
        f'{_w_tc("", w1[0], vmerge="continue")}'
        f'{_w_tc("Tổng số ca/tuần", w1[1], bold=True)}'
        f'{_w_tc("Số ca trống", w1[2], bold=True)}'
        f'{_w_tc("Tổng số ca/tuần", w1[3], bold=True)}'
        f'{_w_tc("Số ca trống", w1[4], bold=True)}'
        '</w:tr>'
    )
    tr_b1 = [tr_h1, tr_h2]
    for r in ROOMS_LIST:
        c1_r = hk1['room_ca'].get(r, 0)
        f1_r = hk1['room_free'].get(r, MAX_CA_PER_ROOM_WEEK)
        c2_r = hk2['room_ca'].get(r, 0)
        f2_r = hk2['room_free'].get(r, MAX_CA_PER_ROOM_WEEK)
        tr_b1.append(
            '<w:tr>'
            f'{_w_tc(r, w1[0], bold=True)}'
            f'{_w_tc(f"{c1_r}/{MAX_CA_PER_ROOM_WEEK}", w1[1])}'
            f'{_w_tc(str(f1_r), w1[2])}'
            f'{_w_tc(f"{c2_r}/{MAX_CA_PER_ROOM_WEEK}", w1[3])}'
            f'{_w_tc(str(f2_r), w1[4])}'
            '</w:tr>'
        )
    t1_ca, t1_fr = hk1['total_ca'], hk1['total_free']
    t2_ca, t2_fr = hk2['total_ca'], hk2['total_free']
    tr_b1.append(
        '<w:tr>'
        f'{_w_tc("Tổng", w1[0], bold=True, color="DC2626")}'
        f'{_w_tc(f"{t1_ca}/{MAX_CA_SYSTEM_WEEK}", w1[1], bold=True, color="DC2626")}'
        f'{_w_tc(str(t1_fr), w1[2], bold=True, color="DC2626")}'
        f'{_w_tc(f"{t2_ca}/{MAX_CA_SYSTEM_WEEK}", w1[3], bold=True, color="DC2626")}'
        f'{_w_tc(str(t2_fr), w1[4], bold=True, color="DC2626")}'
        '</w:tr>'
    )
    tbl_1 = (
        '<w:tbl>'
        f'<w:tblPr><w:tblW w:w="{sum(w1)}" w:type="dxa"/><w:jc w:val="center"/></w:tblPr>'
        f'<w:tblGrid>{g1}</w:tblGrid>{"".join(tr_b1)}</w:tbl>'
    )

    tbl_2 = _build_dept_room_table(hk1)
    tbl_3 = _build_dept_room_table(hk2)
    tbl_4 = _build_dept_session_table(hk1)
    tbl_5 = _build_dept_session_table(hk2)

    # Bảng 6: Tổng kết tỷ lệ khai thác và dư địa 2 Học kỳ
    tbl_6 = _w_simple_table(
        headers=["Chỉ số", "Học kỳ 1", "Học kỳ 2"],
        rows=[
            ["Tổng số ca sử dụng", str(hk1['total_ca']), str(hk2['total_ca'])],
            ["Tỷ lệ khai thác", f"{_fmt_pct_vn(hk1['util_rate'])}%", f"{_fmt_pct_vn(hk2['util_rate'])}%"],
            ["Tỷ lệ ca trống", f"{_fmt_pct_vn(hk1['free_rate'])}%", f"{_fmt_pct_vn(hk2['free_rate'])}%"],
        ],
        col_widths=[3355, 3000, 3000],
        alignments=['left', 'center', 'center'],
    )

    # Bảng 7: Tổng kết số ca cả năm của mỗi đơn vị
    annual_dept = {}
    for src in (hk1['dept_total'], hk2['dept_total']):
        for d, v in src.items():
            annual_dept[d] = annual_dept.get(d, 0) + int(v)
    annual_total_ca = sum(annual_dept.values())
    b7_rows = []
    for d, v in sorted(annual_dept.items(), key=lambda x: (-x[1], x[0])):
        share = round((v / annual_total_ca) * 100, 2) if annual_total_ca else 0.0
        b7_rows.append([d, str(v), _fmt_pct_vn(share)])
    if not b7_rows:
        b7_rows.append(["Chưa có dữ liệu", "0", "0,00"])
    tbl_7 = _w_simple_table(
        headers=["Đơn vị", "Tổng số ca/năm học", "Tỷ trọng sử dụng (%)"],
        rows=b7_rows,
        col_widths=[4555, 2400, 2400],
        alignments=['left', 'center', 'center'],
    )

    # Bảng 8: Tổng hợp vận hành hệ thống cả năm (HK1 + HK2)
    o1, o2 = hk1['ops'], hk2['ops']
    b8_rows = [
        ["Đăng ký phòng Học / Học bù (Đã duyệt / Tổng)", f"{o1['bk_study_ok']}/{o1['bk_study_total']}", f"{o2['bk_study_ok']}/{o2['bk_study_total']}", f"{o1['bk_study_ok']+o2['bk_study_ok']}/{o1['bk_study_total']+o2['bk_study_total']}"],
        ["Đăng ký phòng Thi ngắn hạn (Đã duyệt / Tổng)", f"{o1['bk_exam_ok']}/{o1['bk_exam_total']}", f"{o2['bk_exam_ok']}/{o2['bk_exam_total']}", f"{o1['bk_exam_ok']+o2['bk_exam_ok']}/{o1['bk_exam_total']+o2['bk_exam_total']}"],
        ["Giảng viên Báo vắng (Xác nhận / Tổng)", f"{o1['cancel_ok']}/{o1['cancel_total']}", f"{o2['cancel_ok']}/{o2['cancel_total']}", f"{o1['cancel_ok']+o2['cancel_ok']}/{o1['cancel_total']+o2['cancel_total']}"],
        ["Hỗ trợ kỹ thuật (Đã xong / Tổng)", f"{o1['issue_done']}/{o1['issue_total']}", f"{o2['issue_done']}/{o2['issue_total']}", f"{o1['issue_done']+o2['issue_done']}/{o1['issue_total']+o2['issue_total']}"],
        ["   - Trong đó: Hỗ trợ công tác thi (Ngắt/Mở Internet)", str(o1['issue_exam_net']), str(o2['issue_exam_net']), str(o1['issue_exam_net'] + o2['issue_exam_net'])],
    ]
    tbl_8 = _w_simple_table(
        headers=["Hạng mục vận hành Hệ thống Quản lý Phòng máy", "Học kỳ 1", "Học kỳ 2", "Tổng cả năm"],
        rows=b8_rows,
        col_widths=[4555, 1600, 1600, 1600],
        alignments=['left', 'center', 'center', 'center'],
        sz_pt=10.5,
    )

    body = [
        _build_cslt_header(),
        _w_p(f"TP. Hồ Chí Minh, ngày {today.day:02d} tháng {today.month:02d} năm {today.year}", align="right", sz_pt=12.5, italic=True, before=180, after=240),
        _w_p("BÁO CÁO", align="center", sz_pt=16, bold=True, before=0, after=60),
        _w_p(f"Tần suất khai thác và tổng kết vận hành phòng máy tính năm học {ay}", align="center", sz_pt=13, bold=True, before=0, after=40),
        _w_p("(tại cơ sở 02)", align="center", sz_pt=12.5, bold=True, before=0, after=180),

        _w_p(f"1. Tình hình khai thác phòng máy tính cơ sở 2 năm học {ay}", bold=True, sz_pt=13, before=100, after=60),
        *_section_1_1_parts(ca_cfg),

        _w_p("1.2 Về thực tế tần suất sử dụng phòng máy tính năm học:", bold=True, sz_pt=13, before=120, after=60, first_line=420),
        _w_p("Lịch học phân bố mỗi tại phòng máy tính (chỉ tính lịch chính khóa theo TKB):", sz_pt=13, first_line=420, after=40),
        _w_p("Bảng 1: Thống kê sử dụng phòng máy tính ở 2 Học kỳ", align="center", bold=True, sz_pt=12, after=60),
        tbl_1,

        _w_p(f"Số ca phân bố theo các phòng máy tính của mỗi đơn vị năm học {ay}:", sz_pt=13, before=140, after=40, first_line=420),
        _w_p("Bảng 2: Thống kê sử dụng phòng máy tính Học kỳ I", align="center", bold=True, sz_pt=12, after=60),
        tbl_2,
        _w_p("Bảng 3: Thống kê sử dụng phòng máy tính Học kỳ II", align="center", bold=True, sz_pt=12, before=120, after=60),
        tbl_3,

        _w_p("Số ca phân bố theo buổi của mỗi đơn vị:", sz_pt=13, before=140, after=40, first_line=420),
        _w_p("Bảng 4: Thống kê sử dụng phòng máy tính Học kỳ I", align="center", bold=True, sz_pt=12, after=60),
        tbl_4,
        _w_p("Bảng 5: Thống kê sử dụng phòng máy tính Học kỳ II", align="center", bold=True, sz_pt=12, before=120, after=60),
        tbl_5,

        _w_p(f"2. Tổng hợp và phân tích về tình trạng sử dụng phòng máy tính năm học {ay} dựa vào các thống kê trên:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("2.1 Phân tích thực trạng khai thác và dư địa:", bold=True, sz_pt=13, before=80, after=60, first_line=420),
        _w_p("Bảng 6: Tổng kết tỷ lệ khai thác và dư địa của phòng máy tính", align="center", bold=True, sz_pt=12, after=60),
        tbl_6,
        _w_p(
            f"Ở Học kỳ I, tỷ lệ khai thác đạt {_fmt_pct_vn(hk1['util_rate'])}% ({hk1['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca, trống {hk1['total_free']} ca); "
            f"Học kỳ II đạt {_fmt_pct_vn(hk2['util_rate'])}% ({hk2['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca, trống {hk2['total_free']} ca).",
            align="both", sz_pt=13, before=80, after=100, first_line=420, bold_prefix="Nhận xét: ",
        ),

        _w_p("2.2 Đơn vị sử dụng chủ lực:", bold=True, sz_pt=13, before=80, after=60, first_line=420),
        _w_p(f"Dưới đây là bảng tổng hợp các đơn vị sử dụng phòng máy tính năm học {ay}:", sz_pt=13, first_line=420, after=40),
        _w_p("Bảng 7: Tổng kết số ca của mỗi đơn vị trong năm học", align="center", bold=True, sz_pt=12, after=60),
        tbl_7,

        _w_p(f"2.3 Tổng hợp vận hành Hệ thống Quản lý Phòng máy cả năm học {ay}:", bold=True, sz_pt=13, before=120, after=60, first_line=420),
        _w_p("Bảng 8: Tổng hợp số liệu vận hành hệ thống (Học kỳ 1 + Học kỳ 2)", align="center", bold=True, sz_pt=12, after=60),
        tbl_8,

        _w_p("3. Thuận lợi và khó khăn:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("3.1 Thuận lợi:", bold=True, sz_pt=13, first_line=420, after=40),
        _w_p("- Hệ thống phòng máy tính đã được nâng cấp đồng bộ, hạ tầng mạng (LAN, Wi-Fi) ổn định, đáp ứng tốt các yêu cầu học thuật hiện đại.", align="both", sz_pt=13, first_line=420),
        _w_p("- Nhìn chung lịch học thực hành phân bố bước đầu đã có sự điều phối từ phòng Đào tạo và phòng Quản trị Thiết bị, tránh tình trạng quá tải cục bộ hoàn toàn.", align="both", sz_pt=13, first_line=420),

        _w_p("3.2 Khó khăn:", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Cường độ sử dụng phòng máy tính tập trung cao vào một học kỳ và các ngày giữa tuần, trong khi giai đoạn thấp điểm còn nhiều ca trống.", align="both", sz_pt=13, first_line=420, bold_prefix="- Tình trạng mất cân đối phân bổ lịch học: "),
        _w_p("Tình trạng các đơn vị sử dụng đăng ký sát tuần học bắt đầu môn thực hành gây khó khăn lớn trong việc chuẩn bị thiết bị và cài đặt các phần mềm chuyên ngành.", align="both", sz_pt=13, first_line=420, bold_prefix="- Bất cập trong quy trình đăng ký và công tác triển khai kỹ thuật: "),

        _w_p("4. Kiến nghị:", bold=True, sz_pt=13, before=160, after=60),
        _w_p("4.1 Siết chặt quy trình đăng ký và chuẩn hóa kỹ thuật:", bold=True, sz_pt=13, first_line=420, after=40),
        _w_p("Quy định tất cả các đơn vị phải gửi kế hoạch sử dụng phòng máy tính và danh mục phần mềm về Phòng Quản trị Thiết bị trước ít nhất 3 tuần bắt đầu môn học.", align="both", sz_pt=13, first_line=420, bold_prefix="- Thời hạn đăng ký bắt buộc: "),
        _w_p("Đối với các phần mềm mới, đơn vị đăng ký phải cung cấp bộ cài và giấy phép bản quyền hợp lệ trong lúc đăng ký sử dụng phòng.", align="both", sz_pt=13, first_line=420, bold_prefix="- Quy trình duyệt phần mềm: "),

        _w_p("4.2 Chiến lược phân bổ và khai thác tài nguyên (Tối ưu hóa):", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Đề xuất phối hợp với phòng Đào tạo cân đối các học phần thực hành giữa 2 học kỳ nhằm giảm áp lực tập trung cao độ vào một học kỳ.", align="both", sz_pt=13, first_line=420, bold_prefix="- Cân đối lại “Ca học” giữa 2 Học kỳ: "),

        _w_p("4.3 Khuyến nghị đối với các đơn vị sử dụng:", bold=True, sz_pt=13, before=80, first_line=420, after=40),
        _w_p("Các đơn vị sử dụng chủ động phối hợp sớm với Phòng Quản trị Thiết bị về kế hoạch lịch học, lịch thi và phần mềm chuyên ngành trước năm học mới.", align="both", sz_pt=13, first_line=420, bold_prefix="- Chủ động đăng ký sớm: "),

        _w_p("5. Kết luận:", bold=True, sz_pt=13, before=160, after=60),
        _w_p(
            f"- Trong năm học {ay}, hệ thống phòng máy tính tại Cơ sở 02 đã đáp ứng cơ bản nhu cầu giảng dạy, học tập và tổ chức thi của các đơn vị "
            f"(Học kỳ I: {hk1['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca – {_fmt_pct_vn(hk1['util_rate'])}%; Học kỳ II: {hk2['total_ca']}/{MAX_CA_SYSTEM_WEEK} ca – {_fmt_pct_vn(hk2['util_rate'])}%).",
            align="both", sz_pt=13, first_line=420,
        ),
        _w_p(
            f"Trên đây là báo cáo tình hình sử dụng phòng máy tính năm học {ay} tại Cơ sở 2, kính báo cáo Ban Giám hiệu và các đơn vị liên quan xem xét, chỉ đạo.",
            align="both", sz_pt=13, before=100, first_line=420,
        ),
    ]
    return _pack_docx(body), f"BaoCao_TongKet_CaNam_PhongMay_{ay}.docx"
