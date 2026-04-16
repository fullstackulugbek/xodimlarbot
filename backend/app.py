from __future__ import annotations

import json
import os
import threading
from datetime import datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

import requests
from dotenv import load_dotenv
from flask import Flask, jsonify, request, send_file
from flask_cors import CORS
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent


def parse_csv_env(name: str, *, strip_trailing_slash: bool = False) -> list[str]:
    raw = os.getenv(name, '')
    values: list[str] = []
    for item in raw.split(','):
        value = item.strip()
        if not value:
            continue
        if strip_trailing_slash:
            value = value.rstrip('/')
        values.append(value)
    return values


DATA_DIR = Path(os.getenv('DATA_DIR', str(BASE_DIR / 'data'))).expanduser().resolve()
DATA_DIR.mkdir(parents=True, exist_ok=True)

JSON_PATH = DATA_DIR / 'submissions.json'
EXCEL_PATH = DATA_DIR / os.getenv('EXCEL_FILE_NAME', 'xodimlar.xlsx')
BOT_TOKEN = os.getenv('BOT_TOKEN', '').strip()
ADMIN_CHAT_IDS = parse_csv_env('ADMIN_CHAT_IDS')
FRONTEND_ORIGINS = parse_csv_env('FRONTEND_ORIGINS', strip_trailing_slash=True)
TIMEZONE = ZoneInfo('Asia/Tashkent')
LOCK = threading.Lock()

REQUIRED_FIELDS = [
    'full_name',
    'phone',
    'branch',
    'position',
    'gender',
    'birth_date',
    'work_start_year',
    'work_start_month',
]

TEACHER_POSITION = 'Ustoz'

app = Flask(__name__)
if FRONTEND_ORIGINS:
    CORS(app, resources={r'/api/*': {'origins': FRONTEND_ORIGINS}})
else:
    CORS(app, resources={r'/api/*': {'origins': '*'}})


def pretty_bool(value: Any, positive: str = 'Ha', negative: str = "Yo'q") -> str:
    return positive if str(value).lower() == 'true' else negative


def split_date_parts(value: Any) -> tuple[str, str, str]:
    raw = str(value or '').strip()
    if not raw:
        return '', '', ''

    try:
        if '.' in raw:
            parsed = datetime.strptime(raw, '%d.%m.%Y')
        else:
            parsed = datetime.strptime(raw, '%Y-%m-%d')
        return parsed.strftime('%Y'), parsed.strftime('%m'), parsed.strftime('%d')
    except ValueError:
        return '', '', ''


def normalize_payload(payload: dict[str, Any]) -> dict[str, str]:
    is_unmarried = str(payload.get('spouse_unmarried', 'false')).lower() == 'true'
    is_divorced = str(payload.get('spouse_divorced', 'false')).lower() == 'true'

    return {
        'sent_at': datetime.now(TIMEZONE).strftime('%Y-%m-%d %H:%M:%S'),
        'full_name': str(payload.get('full_name', '')).strip(),
        'phone': str(payload.get('phone', '')).strip(),
        'branch': str(payload.get('branch', '')).strip(),
        'position': str(payload.get('position', '')).strip(),
        'teacher_subject': str(payload.get('teacher_subject', '')).strip(),
        'gender': str(payload.get('gender', '')).strip(),
        'birth_date': str(payload.get('birth_date', '')).strip(),
        'work_start_year': str(payload.get('work_start_year', '')).strip(),
        'work_start_month': str(payload.get('work_start_month', '')).strip(),
        'father_name': str(payload.get('father_name', '')).strip(),
        'father_deceased': pretty_bool(payload.get('father_deceased'), 'Vafot etgan', 'Tirik'),
        'father_phone': str(payload.get('father_phone', '')).strip(),
        'father_birth_date': str(payload.get('father_birth_date', '')).strip(),
        'mother_name': str(payload.get('mother_name', '')).strip(),
        'mother_deceased': pretty_bool(payload.get('mother_deceased'), 'Vafot etgan', 'Tirik'),
        'mother_birth_date': str(payload.get('mother_birth_date', '')).strip(),
        'mother_phone': str(payload.get('mother_phone', '')).strip(),
        'spouse_name': str(payload.get('spouse_name', '')).strip(),
        'spouse_deceased': pretty_bool(payload.get('spouse_deceased'), 'Vafot etgan', "Yo'q"),
        'spouse_unmarried': pretty_bool(payload.get('spouse_unmarried'), 'Ha', "Yo'q"),
        'spouse_divorced': pretty_bool(payload.get('spouse_divorced'), 'Ha', "Yo'q"),
        'spouse_birth_date': str(payload.get('spouse_birth_date', '')).strip(),
        'spouse_phone': str(payload.get('spouse_phone', '')).strip(),
        'child1_name': str(payload.get('child1_name', '')).strip(),
        'child1_none': pretty_bool(payload.get('child1_none')),
        'child1_birth_date': str(payload.get('child1_birth_date', '')).strip(),
        'child2_name': str(payload.get('child2_name', '')).strip(),
        'child2_none': pretty_bool(payload.get('child2_none')),
        'child2_birth_date': str(payload.get('child2_birth_date', '')).strip(),
        'child3_name': str(payload.get('child3_name', '')).strip(),
        'child3_none': pretty_bool(payload.get('child3_none')),
        'child3_birth_date': str(payload.get('child3_birth_date', '')).strip(),
        'father_in_law_name': "Yo'q" if (is_unmarried or is_divorced) else str(payload.get('father_in_law_name', '')).strip(),
        'father_in_law_deceased': "Yo'q" if (is_unmarried or is_divorced) else pretty_bool(payload.get('father_in_law_deceased'), 'Vafot etgan', 'Tirik'),
        'father_in_law_birth_date': '' if (is_unmarried or is_divorced) else str(payload.get('father_in_law_birth_date', '')).strip(),
        'mother_in_law_name': "Yo'q" if (is_unmarried or is_divorced) else str(payload.get('mother_in_law_name', '')).strip(),
        'mother_in_law_deceased': "Yo'q" if (is_unmarried or is_divorced) else pretty_bool(payload.get('mother_in_law_deceased'), 'Vafot etgan', 'Tirik'),
        'mother_in_law_birth_date': '' if (is_unmarried or is_divorced) else str(payload.get('mother_in_law_birth_date', '')).strip(),
    }


def validate_payload(payload: dict[str, Any]) -> str | None:
    for field in REQUIRED_FIELDS:
        if not str(payload.get(field, '')).strip():
            return f'Majburiy maydon to‘ldirilmagan: {field}'

    if str(payload.get('position', '')).strip() == TEACHER_POSITION and not str(payload.get('teacher_subject', '')).strip():
        return 'Ustoz uchun fan yo‘nalishini tanlash majburiy.'

    return None


def load_submissions() -> list[dict[str, str]]:
    if not JSON_PATH.exists():
        return []
    try:
        return json.loads(JSON_PATH.read_text(encoding='utf-8'))
    except json.JSONDecodeError:
        return []


def save_submissions(rows: list[dict[str, str]]) -> None:
    JSON_PATH.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding='utf-8')


def build_excel(rows: list[dict[str, str]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Xodimlar'

    headers = [
        '№', 'Yuborilgan vaqt', 'F.I.SH', 'Telefon', 'Filial', 'Lavozim', "Fan yo'nalishi", 'Jinsi',
        "Tug'ilgan yil", "Tug'ilgan oy", "Tug'ilgan kun", 'Ish boshlagan yil', 'Ish boshlagan oy',
        'Otasi F.I.SH', 'Otasi holati', 'Otasi telefoni', "Otasi tug'ilgan yil", "Otasi tug'ilgan oy", "Otasi tug'ilgan kun",
        'Onasi F.I.SH', 'Onasi holati', "Onasi tug'ilgan yil", "Onasi tug'ilgan oy", "Onasi tug'ilgan kun", 'Onasi telefoni',
        "Turmush o'rtog'i F.I.SH", "Turmush o'rtog'i vafot etgan", 'Turmush qurmaganman', 'Ajrashganman',
        "Turmush o'rtog'i tug'ilgan yil", "Turmush o'rtog'i tug'ilgan oy", "Turmush o'rtog'i tug'ilgan kun", "Turmush o'rtog'i telefoni",
        '1-farzand F.I.SH', "1-farzand yo'q", "1-farzand tug'ilgan yil", "1-farzand tug'ilgan oy", "1-farzand tug'ilgan kun",
        '2-farzand F.I.SH', "2-farzand yo'q", "2-farzand tug'ilgan yil", "2-farzand tug'ilgan oy", "2-farzand tug'ilgan kun",
        '3-farzand F.I.SH', "3-farzand yo'q", "3-farzand tug'ilgan yil", "3-farzand tug'ilgan oy", "3-farzand tug'ilgan kun",
        'Qaynota F.I.SH', 'Qaynota holati', "Qaynota tug'ilgan yil", "Qaynota tug'ilgan oy", "Qaynota tug'ilgan kun",
        'Qaynona F.I.SH', 'Qaynona holati', "Qaynona tug'ilgan yil", "Qaynona tug'ilgan oy", "Qaynona tug'ilgan kun",
    ]
    ws.append(headers)

    for idx, item in enumerate(rows, start=1):
        employee_birth = split_date_parts(item.get('birth_date'))
        father_birth = split_date_parts(item.get('father_birth_date'))
        mother_birth = split_date_parts(item.get('mother_birth_date'))
        spouse_birth = split_date_parts(item.get('spouse_birth_date'))
        child1_birth = split_date_parts(item.get('child1_birth_date'))
        child2_birth = split_date_parts(item.get('child2_birth_date'))
        child3_birth = split_date_parts(item.get('child3_birth_date'))
        father_in_law_birth = split_date_parts(item.get('father_in_law_birth_date'))
        mother_in_law_birth = split_date_parts(item.get('mother_in_law_birth_date'))

        ws.append([
            idx,
            item.get('sent_at', ''),
            item.get('full_name', ''),
            item.get('phone', ''),
            item.get('branch', ''),
            item.get('position', ''),
            item.get('teacher_subject', ''),
            item.get('gender', ''),
            employee_birth[0], employee_birth[1], employee_birth[2],
            item.get('work_start_year', ''),
            item.get('work_start_month', ''),
            item.get('father_name', ''),
            item.get('father_deceased', ''),
            item.get('father_phone', ''),
            father_birth[0], father_birth[1], father_birth[2],
            item.get('mother_name', ''),
            item.get('mother_deceased', ''),
            mother_birth[0], mother_birth[1], mother_birth[2],
            item.get('mother_phone', ''),
            item.get('spouse_name', ''),
            item.get('spouse_deceased', ''),
            item.get('spouse_unmarried', ''),
            item.get('spouse_divorced', ''),
            spouse_birth[0], spouse_birth[1], spouse_birth[2],
            item.get('spouse_phone', ''),
            item.get('child1_name', ''),
            item.get('child1_none', ''),
            child1_birth[0], child1_birth[1], child1_birth[2],
            item.get('child2_name', ''),
            item.get('child2_none', ''),
            child2_birth[0], child2_birth[1], child2_birth[2],
            item.get('child3_name', ''),
            item.get('child3_none', ''),
            child3_birth[0], child3_birth[1], child3_birth[2],
            item.get('father_in_law_name', ''),
            item.get('father_in_law_deceased', ''),
            father_in_law_birth[0], father_in_law_birth[1], father_in_law_birth[2],
            item.get('mother_in_law_name', ''),
            item.get('mother_in_law_deceased', ''),
            mother_in_law_birth[0], mother_in_law_birth[1], mother_in_law_birth[2],
        ])

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)

    for column in ws.columns:
        max_length = 0
        col_letter = column[0].column_letter
        for cell in column:
            value_length = len(str(cell.value or ''))
            if value_length > max_length:
                max_length = value_length
        ws.column_dimensions[col_letter].width = min(max(max_length + 2, 12), 28)

    ws.freeze_panes = 'A2'
    wb.save(EXCEL_PATH)


def notify_admins(last_row: dict[str, str]) -> None:
    if not BOT_TOKEN or not ADMIN_CHAT_IDS:
        return

    text = (
        "Yangi xodim anketasi yuborildi.\n"
        f"F.I.SH: {last_row.get('full_name', '')}\n"
        f"Telefon: {last_row.get('phone', '')}\n"
        f"Filial: {last_row.get('branch', '')}\n"
        f"Lavozim: {last_row.get('position', '')}"
    )

    for chat_id in ADMIN_CHAT_IDS:
        try:
            requests.post(
                f'https://api.telegram.org/bot{BOT_TOKEN}/sendMessage',
                data={'chat_id': chat_id, 'text': text},
                timeout=60,
            )
            with EXCEL_PATH.open('rb') as file_obj:
                requests.post(
                    f'https://api.telegram.org/bot{BOT_TOKEN}/sendDocument',
                    data={'chat_id': chat_id},
                    files={'document': (EXCEL_PATH.name, file_obj)},
                    timeout=120,
                )
        except requests.RequestException:
            continue


@app.get('/')
def home() -> tuple[dict[str, Any], int]:
    return {'success': True, 'message': 'Xodimlar backend ishlayapti.'}, 200


@app.get('/api/health')
def health() -> tuple[dict[str, Any], int]:
    return {'success': True, 'message': 'OK'}, 200


@app.get('/api/stats')
def stats() -> tuple[dict[str, Any], int]:
    rows = load_submissions()
    return {'success': True, 'total_rows': len(rows)}, 200


@app.get('/api/export')
def export_excel():
    if not EXCEL_PATH.exists():
        return jsonify({'success': False, 'error': 'Excel hali yaratilmagan.'}), 404
    return send_file(EXCEL_PATH, as_attachment=True, download_name=EXCEL_PATH.name)


@app.post('/api/submit')
def submit() -> tuple[dict[str, Any], int]:
    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict):
        return {'success': False, 'error': 'Noto‘g‘ri JSON yuborildi.'}, 400

    validation_error = validate_payload(payload)
    if validation_error:
        return {'success': False, 'error': validation_error}, 400

    normalized = normalize_payload(payload)

    with LOCK:
        rows = load_submissions()
        rows.append(normalized)
        save_submissions(rows)
        build_excel(rows)
        total_rows = len(rows)

    notify_admins(normalized)

    return {
        'success': True,
        'message': 'Ma‘lumot saqlandi, Excel yangilandi va adminlarga yuborildi.',
        'total_rows': total_rows,
    }, 200


if __name__ == '__main__':
    port = int(os.getenv('PORT', '5000'))
    app.run(host='0.0.0.0', port=port, debug=True)
