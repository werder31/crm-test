import os
from datetime import date, datetime, timedelta, timezone
import csv
import re
import uuid
from functools import wraps
from io import BytesIO
from urllib.parse import parse_qsl, quote, urlencode, urlparse
from flask import Flask, render_template, request, redirect, url_for, session, jsonify, send_file
from dotenv import load_dotenv
import mysql.connector
from mysql.connector import Error
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename
from apscheduler.schedulers.background import BackgroundScheduler
from openpyxl import Workbook, load_workbook
from pypdf import PdfReader
import smtplib
import requests
import json
from email.message import EmailMessage

load_dotenv()

app = Flask(__name__, template_folder="templates", static_folder="static")
app.secret_key = os.getenv("FLASK_SECRET_KEY", "change-this-secret")
app.config['JSON_AS_ASCII'] = False
app.config['UTF8'] = True

UPLOAD_FOLDER = os.path.join(app.root_path, "static", "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


def scoped_flash(message, category='message'):
    endpoint = request.endpoint or 'unknown'
    scoped_messages = session.get('_scoped_flash_messages') or {}
    scoped_messages.setdefault(endpoint, []).append((category, str(message)))
    session['_scoped_flash_messages'] = scoped_messages
    session.modified = True


def normalize_redirect_target(target):
    if not target:
        return None

    if not isinstance(target, str):
        target = str(target)

    target = target.strip()
    if not target:
        return None

    parsed = urlparse(target)
    if parsed.scheme:
        if parsed.scheme not in {'http', 'https'} or parsed.netloc != request.host:
            return None
        path = parsed.path or '/'
        if is_unsafe_post_save_target(path):
            return None
        query_pairs = [
            (key, value)
            for key, value in parse_qsl(parsed.query, keep_blank_values=True)
            if key not in {'post_save_close', 'post_save_success', 'post_save_return_to'}
        ]
        if query_pairs:
            return f'{path}?{urlencode(query_pairs)}'
        return path

    if target.startswith('/'):
        if target.startswith('//'):
            return None

        path = parsed.path or target
        if is_unsafe_post_save_target(path):
            return None

        query_pairs = [
            (key, value)
            for key, value in parse_qsl(parsed.query, keep_blank_values=True)
            if key not in {'post_save_close', 'post_save_success', 'post_save_return_to'}
        ]
        if query_pairs:
            return f'{path}?{urlencode(query_pairs)}'
        return path

    return None


@app.before_request
def remember_previous_page_for_post_save():
    if request.method != 'GET':
        return

    safe_target = normalize_redirect_target(request.referrer)
    if safe_target and safe_target != request.full_path:
        session['return_to'] = safe_target
        session.modified = True
        return

    session.pop('return_to', None)
    session.modified = True


def append_post_save_query_params(target):
    safe_target = normalize_redirect_target(target)
    if not safe_target:
        return '/'

    separator = '&' if '?' in safe_target else '?'
    encoded_return_target = quote(safe_target, safe='')
    return f"{safe_target}{separator}post_save_close=1&post_save_success=1&post_save_return_to={encoded_return_target}"


def is_unsafe_post_save_target(target):
    if not target:
        return True

    parsed = urlparse(target)
    path = parsed.path.rstrip('/')
    if not path:
        return True

    if path.endswith('/new') or path.endswith('/create'):
        return True

    if '/edit/' in path:
        return True

    return False


def get_post_save_redirect(default_target):
    saved_target = session.pop('return_to', None)
    safe_target = normalize_redirect_target(saved_target)
    if safe_target and not is_unsafe_post_save_target(safe_target):
        return append_post_save_query_params(safe_target)

    safe_default = normalize_redirect_target(default_target)
    if safe_default:
        return append_post_save_query_params(safe_default)

    return append_post_save_query_params('/')


def get_scoped_flashed_messages(with_categories=False):
    endpoint = request.endpoint or 'unknown'
    scoped_messages = session.get('_scoped_flash_messages') or {}
    messages = scoped_messages.pop(endpoint, [])
    if not messages:
        session['_scoped_flash_messages'] = scoped_messages
        session.modified = True
        return []

    if request.args.get('post_save_success') == '1':
        messages = [(category, message) for category, message in messages if category != 'success']

    session['_scoped_flash_messages'] = scoped_messages
    session.modified = True
    if with_categories:
        return messages
    return [message for _, message in messages]


app.jinja_env.globals['get_flashed_messages'] = get_scoped_flashed_messages


COMPANY_IMPORT_FIELDS = {
    "name": "name",
    "company_name": "name",
    "nazva": "name",
    "full_name": "full_name",
    "повна_назва": "full_name",
    "short_name": "short_name",
    "скорочена_назва": "short_name",
    "edrpou": "edrpou",
    "edrpou_code": "edrpou",
    "kod_edrpou": "edrpou",
    "legal_form": "legal_form",
    "org_pravova_forma": "legal_form",
    "reg_address": "reg_address",
    "yuridichna_adresa": "reg_address",
    "actual_address": "actual_address",
    "faktichna_adresa": "actual_address",
    "registration_date": "registration_date",
    "data_reyestratsii": "registration_date",
    "company_status": "company_status",
    "status_kompanii": "company_status",
    "charter_capital": "charter_capital",
    "statutniy_kapital": "charter_capital",
    "charter_capital_currency": "charter_capital_currency",
    "valyuta": "charter_capital_currency",
    "kved_primary": "kved_primary",
    "kved": "kved_primary",
    "kved_additional": "kved_additional",
    "director_name": "director_name",
    "pib_dyrektora": "director_name",
    "founders": "founders",
    "zasnovnyky": "founders",
    "founders_shares": "founders_shares",
    "contact_phone": "contact_phone",
    "telefon": "contact_phone",
    "contact_email": "contact_email",
    "email": "contact_email",
    "website": "website",
    "iban": "iban",
    "bank_name": "bank_name",
    "bank_mfo": "bank_mfo",
    "has_seal": "has_seal",
    "logo_path": "logo_path",
    "responsible_user_id": "responsible_user_id",
}


def normalize_text(value):
    if value is None:
        return ''
    return str(value).strip()


def normalize_header(value):
    return re.sub(r'[^a-zа-я0-9]+', '_', normalize_text(value).lower()).strip('_')


def normalize_company_search_text(value):
    return re.sub(r'[^a-zа-я0-9]+', ' ', normalize_text(value).lower()).strip()


def parse_date_value(value):
    candidate = normalize_text(value)
    if not candidate:
        return None

    for date_format in ('%d.%m.%Y', '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d.%m.%y'):
        try:
            return datetime.strptime(candidate, date_format).date().isoformat()
        except ValueError:
            continue

    return None


def validate_date_range(start_date, end_date):
    if not start_date or not end_date:
        return True

    normalized_start = parse_date_value(start_date)
    normalized_end = parse_date_value(end_date)

    if not normalized_start or not normalized_end:
        return False

    try:
        start = datetime.strptime(normalized_start, '%Y-%m-%d').date()
        end = datetime.strptime(normalized_end, '%Y-%m-%d').date()
    except ValueError:
        return False

    return start <= end


def validate_date_value(value):
    if not value:
        return True
    return parse_date_value(value) is not None


def normalize_form_date(value):
    if not value:
        return None
    return parse_date_value(value)


def collect_date_validation_errors(date_fields):
    errors = []
    for label, value in date_fields:
        if value and not validate_date_value(value):
            errors.append(f'Поле "{label}" має містити коректну дату.')
    return errors


def collect_date_range_validation_errors(start_label, start_date, end_label, end_date, message=None):
    errors = collect_date_validation_errors(((start_label, start_date), (end_label, end_date)))
    if not errors and start_date and end_date and not validate_date_range(start_date, end_date):
        errors.append(message or f'{start_label} не може бути пізнішою за {end_label}.')
    return errors


def extract_dates_from_text(text):
    matches = re.findall(r'\b(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})\b', normalize_text(text))
    result = []
    seen = set()

    for match in matches:
        value = parse_date_value(match)
        if value and value not in seen:
            result.append(value)
            seen.add(value)

    ukrainian_date_pattern = re.compile(r'(\d{1,2})\s+([А-Яа-яІіЇїЄєҐґ]+)\s+(\d{4})')
    for match in ukrainian_date_pattern.finditer(text):
        date_value = parse_ukrainian_date(match.group(0))
        if date_value and date_value not in seen:
            result.append(date_value)
            seen.add(date_value)

    return result


UKRAINIAN_MONTHS = {
    'січня': 1,
    'лютого': 2,
    'березня': 3,
    'квітня': 4,
    'травня': 5,
    'червня': 6,
    'липня': 7,
    'серпня': 8,
    'вересня': 9,
    'жовтня': 10,
    'листопада': 11,
    'грудня': 12,
}


def parse_ukrainian_date(value):
    candidate = normalize_text(value)
    if not candidate:
        return None

    match = re.search(r'(\d{1,2})\s+([А-Яа-яІіЇїЄєҐґ]+)\s+(\d{4})', candidate, flags=re.IGNORECASE)
    if not match:
        return None

    day = int(match.group(1))
    month_name = match.group(2).lower()
    year = int(match.group(3))
    month = UKRAINIAN_MONTHS.get(month_name)
    if not month:
        return None

    try:
        return datetime(year, month, day).date().isoformat()
    except ValueError:
        return None


def clean_contract_line(value):
    cleaned = normalize_text(value)
    cleaned = cleaned.replace('—', '-')
    cleaned = re.sub(r'[_]+', ' ', cleaned)
    cleaned = re.sub(r'\s+', ' ', cleaned)
    cleaned = cleaned.strip(' .,-;:')
    return cleaned


def extract_section_after(lines, marker):
    for index, line in enumerate(lines):
        if marker in line.lower():
            return lines[index + 1:]
    return []


def extract_company_block(lines):
    explicit_markers = ('постачальник:', 'постачник:', 'покупець:', 'замовник:', 'компанія:', 'організація:', 'виконавець:')
    for line in lines:
        lowered = line.lower()
        for marker in explicit_markers:
            if lowered.startswith(marker):
                candidate = clean_contract_line(line.split(':', 1)[1])
                if candidate:
                    return candidate

    for marker in ('виконавець:', 'замовник:', 'постачальник:', 'покупець:', 'підрядник:'):
        block = extract_section_after(lines, marker)
        if not block:
            continue

        candidate_lines = []
        for line in block:
            if not line:
                continue
            lowered = line.lower()
            if any(token in lowered for token in ('тел.', 'тел:', 'р/р', 'мфо', 'єдрпоу', 'підписи', 'підписи', '11.', '10.', '9.')):
                break
            if re.match(r'^[\d]+$', line):
                break
            candidate_lines.append(clean_contract_line(line))
            if len(' '.join(candidate_lines)) > 180:
                break

        candidate = ' '.join(candidate_lines).strip()
        if candidate:
            return candidate

    return ''


def extract_responsible_person(lines):
    for marker in ('відповідальна особа:', 'відповідальна особа', 'підписант:', 'представник:'):
        for line in lines:
            if line.lower().startswith(marker):
                candidate = clean_contract_line(line.split(':', 1)[1])
                if candidate:
                    return candidate

    buyer_block = extract_section_after(lines, 'замовник:')
    if buyer_block:
        person_candidates = [clean_contract_line(line) for line in buyer_block if re.search(r'[А-ЯІЇЄҐA-Z]{1,2}\.[\s-]*[А-ЯІЇЄҐA-Z]{1,2}\.', clean_contract_line(line))]
        if person_candidates:
            return person_candidates[0]

    all_name_candidates = []
    for line in lines:
        cleaned = clean_contract_line(line)
        if re.search(r'[А-ЯІЇЄҐA-Z]{1,2}\.[\s-]*[А-ЯІЇЄҐA-Z]{1,2}\.', cleaned):
            all_name_candidates.append(cleaned)

    if all_name_candidates:
        return all_name_candidates[0]

    return ''


def collect_contact_info(lines):
    emails = []
    phones = []
    seen = set()

    for line in lines:
        lowered = line.lower()
        if 'тел' in lowered or 'phone' in lowered or '@' in lowered or 'р/р' in lowered or 'мфо' in lowered or 'єдрпоу' in lowered:
            for email in re.findall(r'[\w\.-]+@[\w\.-]+\.\w+', line):
                if email not in seen:
                    emails.append(email)
                    seen.add(email)

            for token in re.findall(r'\+?[\d]{2,}[\d\s\-\(\)]{4,}', line):
                cleaned = clean_contract_line(token)
                digits = re.sub(r'[^0-9]', '', cleaned)
                if len(digits) >= 7 and cleaned not in seen:
                    phones.append(cleaned)
                    seen.add(cleaned)

    contact_parts = []
    contact_parts.extend(phones)
    contact_parts.extend(emails)
    return '; '.join(dict.fromkeys(contact_parts))


def build_contract_notes(lines, contract_type, company_name, responsible_person, contact_info):
    filtered = []
    skip_tokens = [
        'договор', 'договір', 'підписи', 'підписи', 'замовник:', 'виконавець:',
        'тел.', 'тел:', 'р/р', 'мфо', 'єдрпоу', 'дата', 'термін', 'відповідальна особа'
    ]

    for line in lines:
        cleaned = clean_contract_line(line)
        if not cleaned:
            continue
        lowered = cleaned.lower()
        if contract_type and cleaned.lower() == contract_type.lower():
            continue
        if company_name and cleaned == company_name:
            continue
        if responsible_person and cleaned == responsible_person:
            continue
        if contact_info and cleaned in contact_info.split('; '):
            continue
        if any(token in lowered for token in skip_tokens):
            continue
        if re.match(r'^[\d]+$', cleaned):
            continue
        if re.search(r'^[\W_]+$', cleaned):
            continue
        filtered.append(cleaned)

    return ' '.join(filtered[:12]).strip()


def parse_contract_text_to_preview(text):
    lines = [clean_contract_line(line) for line in normalize_text(text).replace('\r', '').splitlines() if clean_contract_line(line)]
    preview = {
        'company_name': '',
        'contract_type': '',
        'start_date': '',
        'end_date': '',
        'responsible_person': '',
        'contact_info': '',
        'notes': '',
        'warnings': [],
    }

    date_values = extract_dates_from_text(text)
    if date_values:
        preview['start_date'] = date_values[0]
        if len(date_values) > 1:
            preview['end_date'] = date_values[-1]

    contract_candidates = [clean_contract_line(line) for line in lines if re.search(r'договір|угода|контракт', line.lower())]
    chosen_contract = ''
    for line in contract_candidates:
        lower = line.lower()
        if '№' in line or 'надання' in lower or 'постачання' in lower or 'послуг' in lower:
            chosen_contract = line
            break
        if len(line) < 80 and not lower.endswith('таке.'):
            chosen_contract = line
            break

    if chosen_contract:
        cleaned_contract = re.sub(r'№\s*\d+.*$', '', chosen_contract, flags=re.IGNORECASE)
        cleaned_contract = re.sub(r'\s+', ' ', cleaned_contract).strip()
        if 'договір про' in cleaned_contract.lower():
            preview['contract_type'] = cleaned_contract.upper()
        else:
            preview['contract_type'] = cleaned_contract
    elif contract_candidates:
        preview['contract_type'] = contract_candidates[0]

    if not preview['contract_type']:
        preview['contract_type'] = 'Договір'

    preview['company_name'] = extract_company_block(lines)
    preview['responsible_person'] = extract_responsible_person(lines)
    preview['contact_info'] = collect_contact_info(lines)
    preview['notes'] = build_contract_notes(lines, preview['contract_type'], preview['company_name'], preview['responsible_person'], preview['contact_info'])

    if not preview['company_name']:
        preview['warnings'].append('Не вдалося автоматично визначити назву компанії.')
    if not preview['responsible_person']:
        preview['warnings'].append('Не вдалося автоматично визначити відповідальну особу.')
    if not preview['start_date']:
        preview['warnings'].append('Не вдалося автоматично визначити дату укладання договору.')
    if not preview['end_date']:
        preview['warnings'].append('Не вдалося автоматично визначити термін дії договору.')

    return preview


def extract_contract_preview_from_pdf(pdf_path):
    try:
        reader = PdfReader(pdf_path)
        text = ''
        for page in reader.pages:
            page_text = page.extract_text() or ''
            text += page_text + '\n'
        return parse_contract_text_to_preview(text)
    except Exception:
        return {
            'company_name': '',
            'contract_type': 'Договір',
            'start_date': '',
            'end_date': '',
            'responsible_person': '',
            'contact_info': '',
            'notes': '',
            'warnings': ['Не вдалося прочитати PDF. Спробуйте завантажити текстовий файл або заповніть поля вручну.'],
        }


def search_matching_company(company_name):
    normalized = normalize_company_search_text(company_name)
    if not normalized:
        return None

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        like = f'%{normalized}%'
        cursor.execute(
            "SELECT id, name, full_name, contact_email FROM companies WHERE LOWER(name) LIKE %s OR LOWER(full_name) LIKE %s OR LOWER(short_name) LIKE %s LIMIT 1",
            (like, like, like),
        )
        result = cursor.fetchone()
        return result
    except Error:
        return None
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def read_company_import_rows(file_storage):
    filename = secure_filename(file_storage.filename)
    ext = filename.rsplit('.', 1)[-1].lower()
    rows = []

    if ext in {'xlsx', 'xlsm'}:
        workbook = load_workbook(BytesIO(file_storage.read()), data_only=True)
        sheet = workbook.active
        headers = [normalize_header(cell.value) for cell in sheet[1]]
        for row in sheet.iter_rows(min_row=2, values_only=True):
            values = list(row)
            row_record = {}
            for idx, header in enumerate(headers):
                if header:
                    row_record[header] = values[idx] if idx < len(values) else None
            rows.append(row_record)
    elif ext == 'csv':
        text = file_storage.read().decode('utf-8-sig')
        reader = csv.DictReader(text.splitlines())
        for row in reader:
            rows.append({normalize_header(key): value for key, value in row.items()})
    else:
        raise ValueError('Непідтримуваний формат файлу для імпорту компаній.')

    normalized_rows = []
    for row in rows:
        normalized = {}
        for header, value in row.items():
            target = COMPANY_IMPORT_FIELDS.get(header)
            if target:
                normalized[target] = value
        normalized['name'] = normalize_text(normalized.get('name') or normalized.get('full_name'))
        normalized['full_name'] = normalize_text(normalized.get('full_name'))
        normalized['short_name'] = normalize_text(normalized.get('short_name'))
        normalized['edrpou'] = normalize_text(normalized.get('edrpou'))
        normalized['legal_form'] = normalize_text(normalized.get('legal_form'))
        normalized['reg_address'] = normalize_text(normalized.get('reg_address'))
        normalized['actual_address'] = normalize_text(normalized.get('actual_address'))
        normalized['registration_date'] = normalize_text(normalized.get('registration_date'))
        normalized['company_status'] = normalize_text(normalized.get('company_status'))
        normalized['charter_capital'] = normalize_text(normalized.get('charter_capital'))
        normalized['charter_capital_currency'] = normalize_text(normalized.get('charter_capital_currency'))
        normalized['kved_primary'] = normalize_text(normalized.get('kved_primary'))
        normalized['kved_additional'] = normalize_text(normalized.get('kved_additional'))
        normalized['director_name'] = normalize_text(normalized.get('director_name'))
        normalized['founders'] = normalize_text(normalized.get('founders'))
        normalized['founders_shares'] = normalize_text(normalized.get('founders_shares'))
        normalized['contact_phone'] = normalize_text(normalized.get('contact_phone'))
        normalized['contact_email'] = normalize_text(normalized.get('contact_email'))
        normalized['website'] = normalize_text(normalized.get('website'))
        normalized['iban'] = normalize_text(normalized.get('iban'))
        normalized['bank_name'] = normalize_text(normalized.get('bank_name'))
        normalized['bank_mfo'] = normalize_text(normalized.get('bank_mfo'))
        normalized['logo_path'] = normalize_text(normalized.get('logo_path'))
        normalized['has_seal'] = str(normalized.get('has_seal', '')).strip().lower() in {'1', 'true', 'yes', 'так'}
        normalized['responsible_user_id'] = None
        normalized_rows.append(normalized)

    return normalized_rows


def save_company_import_rows(rows):
    saved = []
    skipped = []

    for row in rows:
        if not row.get('name'):
            skipped.append({'name': '', 'reason': 'Назва компанії не вказана.'})
            continue

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO companies (name, full_name, short_name, edrpou, legal_form, reg_address, actual_address, registration_date, company_status, charter_capital, charter_capital_currency, kved_primary, kved_additional, director_name, founders, founders_shares, contact_phone, contact_email, website, iban, bank_name, bank_mfo, has_seal, logo_path, responsible_user_id) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                (
                    row.get('name'),
                    row.get('full_name') or None,
                    row.get('short_name') or None,
                    row.get('edrpou') or None,
                    row.get('legal_form') or None,
                    row.get('reg_address') or None,
                    row.get('actual_address') or None,
                    parse_date_value(row.get('registration_date')) if row.get('registration_date') else None,
                    row.get('company_status') or None,
                    float(row.get('charter_capital')) if row.get('charter_capital') else None,
                    row.get('charter_capital_currency') or None,
                    row.get('kved_primary') or None,
                    row.get('kved_additional') or None,
                    row.get('director_name') or None,
                    row.get('founders') or None,
                    row.get('founders_shares') or None,
                    row.get('contact_phone') or None,
                    row.get('contact_email') or None,
                    row.get('website') or None,
                    row.get('iban') or None,
                    row.get('bank_name') or None,
                    row.get('bank_mfo') or None,
                    1 if row.get('has_seal') else 0,
                    row.get('logo_path') or None,
                    None,
                ),
            )
            connection.commit()
            saved.append(row.get('name'))
        except Error as error:
            skipped.append({'name': row.get('name'), 'reason': str(error)})
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return {'saved': saved, 'skipped': skipped}


def get_company_settings():
    selected_company_id = None
    try:
        selected_company_id = int(session.get('company_settings_company_id'))
    except (TypeError, ValueError):
        selected_company_id = None

    connection = None
    cursor = None
    company = {}

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        if selected_company_id:
            cursor.execute(
                """
                SELECT id, name, full_name, short_name, reg_address, actual_address, iban, bank_name, bank_mfo,
                       contact_phone, contact_email, website, logo_path
                FROM companies
                WHERE id=%s
                LIMIT 1
                """,
                (selected_company_id,),
            )
            company = cursor.fetchone() or {}

        if not company:
            cursor.execute(
                """
                SELECT id, name, full_name, short_name, reg_address, actual_address, iban, bank_name, bank_mfo,
                       contact_phone, contact_email, website, logo_path
                FROM companies
                ORDER BY id ASC
                LIMIT 1
                """
            )
            company = cursor.fetchone() or {}
    except Error:
        company = {}
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return company


def get_db_connection():
    return mysql.connector.connect(
        host=os.getenv("MYSQL_HOST", "127.0.0.1"),
        port=int(os.getenv("MYSQL_PORT", 3306)),
        user=os.getenv("MYSQL_USER", "root"),
        password=os.getenv("MYSQL_PASSWORD", ""),
        database=os.getenv("MYSQL_DATABASE", "testdb"),
        auth_plugin="mysql_native_password",
        charset="utf8mb4",
        use_unicode=True,
    )


def login_required(view_func):
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        if session.get("must_change_password") and request.endpoint != "change_password":
            return redirect(url_for("change_password"))
        return view_func(*args, **kwargs)

    return wrapper


def admin_required(view_func):
    @wraps(view_func)
    def wrapper(*args, **kwargs):
        if session.get("role") != "admin":
            scoped_flash("Недостатньо прав для доступу до цієї сторінки.", "danger")
            return redirect(url_for("index"))
        return view_func(*args, **kwargs)

    return wrapper


@app.route('/settings/import-data', methods=['GET', 'POST'])
@login_required
@admin_required
def import_settings():
    companies = []
    users = get_active_users()
    company_import_summary = None
    contract_preview = None
    contract_warnings = []

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження компаній: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if request.method == 'POST':
        import_type = request.form.get('import_type', '')
        uploaded_file = request.files.get('import_file')

        if not uploaded_file or not uploaded_file.filename:
            scoped_flash('Оберіть файл для імпорту.', 'warning')
            return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_warnings)

        filename = secure_filename(uploaded_file.filename)
        file_ext = filename.rsplit('.', 1)[-1].lower()

        if import_type == 'companies':
            if file_ext not in {'csv', 'xlsx', 'xlsm'}:
                scoped_flash('Для імпорту компаній підтримуються CSV, XLSX та XLSM.', 'warning')
                return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_warnings)

            try:
                rows = read_company_import_rows(uploaded_file)
                company_import_summary = save_company_import_rows(rows)
                if company_import_summary['saved']:
                    scoped_flash(f'Імпортовано компаній: {len(company_import_summary["saved"])}.', 'success')
                if company_import_summary['skipped']:
                    scoped_flash(f'Пропущено записів: {len(company_import_summary["skipped"])}.', 'warning')
            except ValueError as error:
                scoped_flash(str(error), 'warning')
            except Error as error:
                scoped_flash(f'Помилка імпорту компаній: {error}', 'danger')

            return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_warnings)

        if import_type == 'contracts':
            if file_ext != 'pdf':
                scoped_flash('Для імпорту договорів підтримується лише PDF.', 'warning')
                return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_warnings)

            pdf_filename = f'{uuid.uuid4().hex}.pdf'
            pdf_path = os.path.join(UPLOAD_FOLDER, pdf_filename)
            uploaded_file.save(pdf_path)
            contract_preview = extract_contract_preview_from_pdf(pdf_path)
            contract_preview['pdf_path'] = pdf_filename

            matched_company = search_matching_company(contract_preview.get('company_name'))
            if matched_company:
                contract_preview['company_id'] = matched_company['id']
            else:
                contract_preview['company_id'] = ''
                contract_preview['warnings'].append('Компанію не знайдено. Оберіть її зі списку або імпортуйте компанію окремо.')

            if request.form.get('save_contract_import') == '1':
                company_id = request.form.get('company_id')
                contract_type = request.form.get('contract_type', '').strip()
                start_date = request.form.get('start_date') or None
                end_date = request.form.get('end_date') or None
                responsible_person = request.form.get('responsible_person', '').strip()
                contact_info = request.form.get('contact_info', '').strip()
                status = request.form.get('status', 'active')
                notes = request.form.get('notes', '').strip()
                pdf_path_value = request.form.get('source_pdf_path') or pdf_filename

                errors = []
                if not company_id:
                    errors.append('Оберіть компанію для договору.')
                if not contract_type:
                    errors.append('Вкажіть тип договору.')
                if not start_date:
                    errors.append('Вкажіть дату укладання договору.')
                if not end_date:
                    errors.append('Вкажіть термін дії договору.')
                if start_date and end_date and not validate_date_range(start_date, end_date):
                    errors.append('Дата початку не може бути пізнішою за дату завершення.')
                if not responsible_person:
                    errors.append('Вкажіть відповідальну особу.')
                if not contact_info:
                    errors.append('Вкажіть контактну інформацію.')

                if errors:
                    for message in errors:
                        scoped_flash(message, 'warning')
                    contract_preview.update({
                        'company_id': company_id,
                        'contract_type': contract_type,
                        'start_date': start_date,
                        'end_date': end_date,
                        'responsible_person': responsible_person,
                        'contact_info': contact_info,
                        'status': status,
                        'notes': notes,
                        'pdf_path': pdf_path_value,
                    })
                    return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_preview.get('warnings', []))

                try:
                    connection = get_db_connection()
                    cursor = connection.cursor()
                    cursor.execute(
                        "INSERT INTO contracts (company_id, contract_type, start_date, end_date, responsible_person, contact_info, status, notes, pdf_path) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                        (company_id, contract_type, start_date, end_date, responsible_person, contact_info, status, notes, pdf_path_value),
                    )
                    connection.commit()
                    scoped_flash('Договір створено з імпортованих даних.', 'success')
                    return redirect(get_post_save_redirect(url_for('import_settings')))
                except Error as error:
                    scoped_flash(f'Помилка збереження договору: {error}', 'danger')
                finally:
                    if cursor:
                        cursor.close()
                    if connection:
                        connection.close()

            contract_warnings = contract_preview.get('warnings', [])
            return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_warnings)

    return render_template('import_settings.html', companies=companies, users=users, company_import_summary=company_import_summary, contract_preview=contract_preview, contract_warnings=contract_warnings)


@app.route('/settings/company', methods=['GET', 'POST'])
@login_required
@admin_required
def company_settings():
    companies = []
    current_company = None
    selected_company_id = request.args.get('company_id') or session.get('company_settings_company_id')

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()

        if selected_company_id:
            cursor.execute("SELECT * FROM companies WHERE id=%s LIMIT 1", (selected_company_id,))
            current_company = cursor.fetchone()

        if not current_company and companies:
            cursor.execute("SELECT * FROM companies ORDER BY id ASC LIMIT 1")
            current_company = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження налаштувань компанії: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if request.method == 'POST' and request.form.get('save_company_settings') == '1':
        company_id = request.form.get('company_id') or (current_company.get('id') if current_company else None)
        name = (request.form.get('name') or '').strip()
        reg_address = (request.form.get('reg_address') or '').strip()
        actual_address = (request.form.get('actual_address') or '').strip()
        iban = (request.form.get('iban') or '').strip()
        bank_name = (request.form.get('bank_name') or '').strip()
        bank_mfo = (request.form.get('bank_mfo') or '').strip()

        errors = []
        if not company_id:
            errors.append('Оберіть компанію для налаштування.')
        if not name:
            errors.append('Назва компанії обов\'язкова.')
        if not reg_address:
            errors.append('Юридична адреса обов\'язкова.')
        if not actual_address:
            errors.append('Фактична адреса обов\'язкова.')

        if errors:
            for message in errors:
                scoped_flash(message, 'warning')
            current_company = {
                'id': int(company_id) if company_id else None,
                'name': name,
                'reg_address': reg_address,
                'actual_address': actual_address,
                'iban': iban,
                'bank_name': bank_name,
                'bank_mfo': bank_mfo,
            }
            return render_template('company_settings.html', companies=companies, company=current_company)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "UPDATE companies SET name=%s, reg_address=%s, actual_address=%s, iban=%s, bank_name=%s, bank_mfo=%s WHERE id=%s",
                (name, reg_address, actual_address, iban or None, bank_name or None, bank_mfo or None, company_id),
            )
            connection.commit()
            session['company_settings_company_id'] = int(company_id)
            scoped_flash('Налаштування компанії збережено.', 'success')
            return redirect(url_for('company_settings'))
        except Error as error:
            scoped_flash(f'Помилка збереження налаштувань компанії: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    if current_company is None:
        current_company = {}

    return render_template('company_settings.html', companies=companies, company=current_company)


@app.after_request
def set_response_headers(response):
    if response.mimetype == "text/html":
        response.headers['Content-Type'] = 'text/html; charset=utf-8'
    return response


def validate_ajax_csrf():
    token = request.headers.get('X-CSRFToken')
    if not token or token != session.get('csrf_token'):
        return jsonify(success=False, error='CSRF token missing or invalid'), 400
    return None


@app.context_processor
def inject_user():
    unread_alerts = 0
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('SELECT COUNT(*) FROM pharma_alerts WHERE read_flag = 0')
        unread_alerts = cursor.fetchone()[0]
    except Exception:
        unread_alerts = 0
    finally:
        try:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        except Exception:
            pass

    csrf_token = session.get('csrf_token')
    if not csrf_token:
        csrf_token = uuid.uuid4().hex
        session['csrf_token'] = csrf_token

    return {
        "username": session.get("username"),
        "user_id": session.get("user_id"),
        "role": session.get("role", "user"),
        "current_endpoint": request.endpoint,
        "unread_alerts": unread_alerts,
        "csrf_token": csrf_token,
    }


@app.route("/")
@login_required
def index():
    return render_template("index.html", username=session.get("username"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        if not username or not password:
            scoped_flash("Будь ласка, введіть логін і пароль.", "warning")
            return render_template("login.html")

        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute(
                "SELECT id, username, email, password, status, role, must_change_password FROM users WHERE username = %s LIMIT 1",
                (username,),
            )
            user = cursor.fetchone()
        except Error as error:
            scoped_flash(f"Помилка підключення до бази даних: {error}", "danger")
            return render_template("login.html")
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

        if not user or user["status"] != "active":
            scoped_flash("Невірний логін або користувач відключений.", "danger")
            return render_template("login.html")

        if not check_password_hash(user["password"], password):
            scoped_flash("Невірний логін або пароль.", "danger")
            return render_template("login.html")

        session["user_id"] = user["id"]
        session["username"] = user["username"]
        session["role"] = user.get("role", "user")
        session["must_change_password"] = bool(user["must_change_password"])

        if session["must_change_password"]:
            scoped_flash("Будь ласка, змініть пароль перед продовженням.", "warning")
            return redirect(url_for("change_password"))

        return redirect(url_for("index"))

    return render_template("login.html")


@app.route("/change-password", methods=["GET", "POST"])
@login_required
def change_password():
    if request.method == "POST":
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not new_password or not confirm_password:
            scoped_flash("Будь ласка, введіть новий пароль та підтвердження.", "warning")
            return render_template("change_password.html")

        if new_password != confirm_password:
            scoped_flash("Паролі не співпадають.", "danger")
            return render_template("change_password.html")

        hashed_password = generate_password_hash(new_password)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "UPDATE users SET password = %s, must_change_password = 0 WHERE id = %s",
                (hashed_password, session["user_id"]),
            )
            connection.commit()
        except Error as error:
            scoped_flash(f"Помилка оновлення пароля: {error}", "danger")
            return render_template("change_password.html")
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

        session["must_change_password"] = False
        scoped_flash("Пароль успішно змінено.", "success")
        return redirect(url_for("index"))

    return render_template("change_password.html")


@app.route("/panel1")
@login_required
def panel1():
    view = request.args.get("view", "table")
    tickets = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT t.id, t.title, t.description, t.assignees, t.priority, t.status, t.attachments, t.created_at, t.created_by, u.first_name AS author_first_name, u.last_name AS author_last_name "
            "FROM tickets t "
            "LEFT JOIN users u ON t.created_by = u.id "
            "ORDER BY t.created_at DESC"
        )
        all_tickets = cursor.fetchall()
        for ticket in all_tickets:
            if user_can_access_ticket(ticket):
                ticket["can_edit"] = user_can_edit_ticket(ticket)
                ticket["can_change_status"] = user_can_change_status(ticket)
                tickets.append(ticket)
    except Error as error:
        scoped_flash(f"Помилка завантаження тікетів: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    statuses = ["New", "In Progress", "Resolved", "Closed", "Other"]
    board_tickets = {status: [] for status in statuses}
    for ticket in tickets:
        board_tickets.get(ticket.get("status"), board_tickets["Other"]).append(ticket)

    return render_template("panel1.html", tickets=tickets, view=view, statuses=statuses, board_tickets=board_tickets)


@app.route("/panel1/move-ticket", methods=["POST"])
@login_required
def panel1_move_ticket():
    data = request.get_json(silent=True) or {}
    ticket_id = data.get("ticket_id")
    new_status = data.get("status")
    allowed_statuses = ["New", "In Progress", "Resolved", "Closed"]

    if not ticket_id or not new_status:
        return jsonify({"success": False, "error": "Невірні дані для переміщення тікета."}), 400
    if new_status not in allowed_statuses:
        return jsonify({"success": False, "error": "Недопустимий статус."}), 400

    try:
        ticket_id = int(ticket_id)
    except (TypeError, ValueError):
        return jsonify({"success": False, "error": "Невірний ідентифікатор тікета."}), 400

    ticket = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, created_by, assignees FROM tickets WHERE id = %s LIMIT 1",
            (ticket_id,),
        )
        ticket = cursor.fetchone()
    except Error as error:
        return jsonify({"success": False, "error": f"Помилка бази даних: {error}"}), 500
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not ticket or not user_can_access_ticket(ticket):
        return jsonify({"success": False, "error": "Тікет не знайдено або доступ заборонено."}), 403

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute(
            "UPDATE tickets SET status = %s WHERE id = %s",
            (new_status, ticket_id),
        )
        connection.commit()
    except Error as error:
        return jsonify({"success": False, "error": f"Помилка оновлення статусу: {error}"}), 500
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return jsonify({"success": True})


@app.route("/panel2")
@login_required
def panel2():
    # CRM panel: contacts / companies
    tab = request.args.get('tab', 'contacts')
    q = request.args.get('q', '').strip()
    manager_id_raw = request.args.get('manager_id')
    try:
        manager_id = int(manager_id_raw) if manager_id_raw and manager_id_raw.strip() != '' else None
    except (TypeError, ValueError):
        manager_id = None

    contacts = []
    companies = []
    users = get_all_users()

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        if tab == 'companies':
            sql = "SELECT id, name, website, COALESCE(actual_address, reg_address) AS address, responsible_user_id, created_at, updated_at FROM companies"
            params = []
            where = []
            if q:
                where.append("(name LIKE %s OR full_name LIKE %s OR website LIKE %s OR reg_address LIKE %s OR actual_address LIKE %s)")
                params.extend([f"%{q}%", f"%{q}%", f"%{q}%", f"%{q}%", f"%{q}%"])
            if manager_id:
                where.append("responsible_user_id = %s")
                params.append(manager_id)
            if where:
                sql += " WHERE " + " AND ".join(where)
            sql += " ORDER BY name"
            cursor.execute(sql, params)
            companies = cursor.fetchall()
        else:
            # contacts
            sql = (
                "SELECT c.id, c.first_name, c.last_name, c.position, c.telegram_handle, c.notes, c.responsible_user_id, c.company_id, "
                "co.name AS company_name, u.first_name AS manager_first_name, u.last_name AS manager_last_name, c.created_at, c.updated_at, "
                "ci.interaction_at AS last_interaction_at, ci.interaction_type AS last_interaction_type, ci.status AS last_interaction_status "
                "FROM contacts c "
                "LEFT JOIN companies co ON c.company_id = co.id "
                "LEFT JOIN users u ON c.responsible_user_id = u.id "
                "LEFT JOIN contact_interactions ci ON ci.id = (SELECT id FROM contact_interactions WHERE contact_id = c.id ORDER BY interaction_at DESC LIMIT 1)"
            )
            params = []
            where_clauses = []
            if q:
                where_clauses.append("(c.first_name LIKE %s OR c.last_name LIKE %s OR co.name LIKE %s OR c.telegram_handle LIKE %s OR c.notes LIKE %s)")
                params.extend([f"%{q}%"] * 5)
            if manager_id:
                where_clauses.append("c.responsible_user_id = %s")
                params.append(manager_id)
            if where_clauses:
                sql += " WHERE " + " AND ".join(where_clauses)
            sql += " ORDER BY c.last_name, c.first_name"
            cursor.execute(sql, params)
            contacts = cursor.fetchall()

    except Error as error:
        scoped_flash(f"Помилка завантаження CRM-даних: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    # Pass original raw value too for template convenience
    return render_template('panel2.html', tab=tab, q=q, manager_id=manager_id_raw or '', users=users, contacts=contacts, companies=companies)


@app.route('/panel3')
@login_required
def panel3():
    q = request.args.get('q', '').strip()
    status = request.args.get('status', '').strip()
    company_id_raw = request.args.get('company_id')
    try:
        company_id = int(company_id_raw) if company_id_raw and company_id_raw.strip() != '' else None
    except (TypeError, ValueError):
        company_id = None

    contracts = []
    companies = []
    statuses = ['active', 'inactive', 'in progress']

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()

        sql = (
            "SELECT c.id, c.contract_type, c.start_date, c.end_date, c.responsible_person, c.contact_info, c.status, c.pdf_path, co.id AS company_id, co.name AS company_name "
            "FROM contracts c "
            "LEFT JOIN companies co ON c.company_id = co.id"
        )
        params = []
        where = []
        if q:
            where.append("(co.name LIKE %s OR c.contract_type LIKE %s OR c.responsible_person LIKE %s OR c.contact_info LIKE %s)")
            params.extend([f"%{q}%", f"%{q}%", f"%{q}%", f"%{q}%"])
        if status:
            where.append("c.status = %s")
            params.append(status)
        if company_id:
            where.append("c.company_id = %s")
            params.append(company_id)
        if where:
            sql += " WHERE " + " AND ".join(where)
        sql += " ORDER BY c.start_date DESC"

        cursor.execute(sql, params)
        contracts = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження договорів: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('panel3.html', contracts=contracts, companies=companies, q=q, status=status, company_id=company_id, statuses=statuses)


@app.route('/panel3/contracts/new', methods=['GET', 'POST'])
@login_required
def panel3_contract_create():
    companies = []
    users = get_active_users()
    selected_company_id = request.args.get('company_id')
    contract = {
        'company_id': selected_company_id,
        'contract_type': '',
        'start_date': '',
        'end_date': '',
        'responsible_person': '',
        'contact_info': '',
        'status': 'active',
        'notes': '',
        'pdf_path': None,
    }

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження компаній: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if request.method == 'POST':
        company_id = request.form.get('company_id')
        contract_type = request.form.get('contract_type', '').strip()
        start_date = request.form.get('start_date') or None
        end_date = request.form.get('end_date') or None
        responsible_person = request.form.get('responsible_person', '').strip()
        contact_info = request.form.get('contact_info', '').strip()
        status = request.form.get('status', 'active')
        notes = request.form.get('notes', '').strip()
        pdf_file = request.files.get('pdf_file')
        pdf_path = None

        contract = {
            'company_id': company_id,
            'contract_type': contract_type,
            'start_date': start_date,
            'end_date': end_date,
            'responsible_person': responsible_person,
            'contact_info': contact_info,
            'status': status,
            'notes': notes,
            'pdf_path': None,
        }

        errors = []
        if not company_id:
            errors.append('Оберіть компанію.')
        if not contract_type:
            errors.append('Вкажіть тип договору.')
        if not start_date:
            errors.append('Вкажіть дату укладання договору.')
        if not end_date:
            errors.append('Вкажіть термін дії договору.')
        errors.extend(collect_date_range_validation_errors('Дата укладання', start_date, 'Термін дії', end_date, 'Дата початку не може бути пізнішою за дату завершення.'))
        if not responsible_person:
            errors.append('Вкажіть відповідальну особу.')
        if not contact_info:
            errors.append('Вкажіть контактну інформацію.')
        if pdf_file and pdf_file.filename:
            filename = secure_filename(pdf_file.filename)
            if not filename.lower().endswith('.pdf'):
                errors.append('Дозволено лише PDF-файли.')
            else:
                target_path = os.path.join(UPLOAD_FOLDER, filename)
                pdf_file.save(target_path)
                pdf_path = filename
                contract['pdf_path'] = filename

        if errors:
            for message in errors:
                scoped_flash(message, 'warning')
            return render_template('contract_form.html', form_mode='new', contract=contract, companies=companies, users=users)

        start_date = normalize_form_date(start_date)
        end_date = normalize_form_date(end_date)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO contracts (company_id, contract_type, start_date, end_date, responsible_person, contact_info, status, notes, pdf_path) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)",
                (company_id, contract_type, start_date, end_date, responsible_person, contact_info, status, notes, pdf_path),
            )
            connection.commit()
            scoped_flash('Договір створено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel3')))
        except Error as error:
            scoped_flash(f"Помилка створення договору: {error}", 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('contract_form.html', form_mode='new', contract=contract, companies=companies, users=users)


@app.route('/panel3/contracts/view/<int:contract_id>')
@login_required
def panel3_contract_view(contract_id):
    contract = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT c.id, c.company_id, c.contract_type, c.start_date, c.end_date, c.responsible_person, c.contact_info, c.status, c.notes, c.pdf_path, co.name AS company_name FROM contracts c LEFT JOIN companies co ON c.company_id = co.id WHERE c.id = %s LIMIT 1",
            (contract_id,),
        )
        contract = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження договору: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not contract:
        scoped_flash('Договір не знайдено.', 'danger')
        return redirect(url_for('panel3'))

    return render_template('contract_view.html', contract=contract)


@app.route('/panel3/contracts/edit/<int:contract_id>', methods=['GET', 'POST'])
@login_required
def panel3_contract_edit(contract_id):
    contract = None
    companies = []
    users = get_active_users()
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()
        cursor.execute("SELECT * FROM contracts WHERE id = %s LIMIT 1", (contract_id,))
        contract = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження договору: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not contract:
        scoped_flash('Договір не знайдено.', 'danger')
        return redirect(url_for('panel3'))

    if request.method == 'POST':
        company_id = request.form.get('company_id')
        contract_type = request.form.get('contract_type', '').strip()
        start_date = request.form.get('start_date') or None
        end_date = request.form.get('end_date') or None
        responsible_person = request.form.get('responsible_person', '').strip()
        contact_info = request.form.get('contact_info', '').strip()
        status = request.form.get('status', 'active')
        notes = request.form.get('notes', '').strip()
        pdf_file = request.files.get('pdf_file')
        pdf_path = contract.get('pdf_path')
        expected_updated_at = request.form.get('expected_updated_at')

        errors = []
        if not company_id:
            errors.append('Оберіть компанію.')
        if not contract_type:
            errors.append('Вкажіть тип договору.')
        if not start_date:
            errors.append('Вкажіть дату укладання договору.')
        if not end_date:
            errors.append('Вкажіть термін дії договору.')
        errors.extend(collect_date_range_validation_errors('Дата укладання', start_date, 'Термін дії', end_date, 'Дата початку не може бути пізнішою за дату завершення.'))
        if not responsible_person:
            errors.append('Вкажіть відповідальну особу.')
        if not contact_info:
            errors.append('Вкажіть контактну інформацію.')
        if pdf_file and pdf_file.filename:
            filename = secure_filename(pdf_file.filename)
            if not filename.lower().endswith('.pdf'):
                errors.append('Дозволено лише PDF-файли.')
            else:
                target_path = os.path.join(UPLOAD_FOLDER, filename)
                pdf_file.save(target_path)
                pdf_path = filename

        if errors:
            for message in errors:
                scoped_flash(message, 'warning')
            contract.update({
                'company_id': company_id,
                'contract_type': contract_type,
                'start_date': start_date,
                'end_date': end_date,
                'responsible_person': responsible_person,
                'contact_info': contact_info,
                'status': status,
                'notes': notes,
                'pdf_path': pdf_path,
            })
            return render_template('contract_form.html', form_mode='edit', contract=contract, companies=companies, users=users)

        start_date = normalize_form_date(start_date)
        end_date = normalize_form_date(end_date)

        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT updated_at FROM contracts WHERE id=%s LIMIT 1', (contract_id,))
            current_row = cursor.fetchone()
            if not current_row:
                scoped_flash('Договір не знайдено.', 'danger')
                return redirect(url_for('panel3'))

            current_updated_at = current_row.get('updated_at')
            if has_update_conflict(current_updated_at, expected_updated_at):
                scoped_flash('Договір було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel3_contract_edit', contract_id=contract_id))

            cursor.execute(
                "UPDATE contracts SET company_id=%s, contract_type=%s, start_date=%s, end_date=%s, responsible_person=%s, contact_info=%s, status=%s, notes=%s, pdf_path=%s WHERE id=%s AND updated_at=%s",
                (company_id, contract_type, start_date, end_date, responsible_person, contact_info, status, notes, pdf_path, contract_id, current_updated_at),
            )
            if cursor.rowcount == 0:
                scoped_flash('Договір було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel3_contract_edit', contract_id=contract_id))
            connection.commit()
            scoped_flash('Договір оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel3_contract_view', contract_id=contract_id)))
        except Error as error:
            scoped_flash(f"Помилка оновлення договору: {error}", 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('contract_form.html', form_mode='edit', contract=contract, companies=companies, users=users)


@app.route('/panel2/companies/view/<int:company_id>')
@login_required
def panel2_company_view(company_id):
    company = None
    contacts = []
    contracts = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT * FROM companies WHERE id=%s LIMIT 1", (company_id,))
        company = cursor.fetchone()
        if company:
            cursor.execute("SELECT id, first_name, last_name, position FROM contacts WHERE company_id=%s ORDER BY last_name, first_name", (company_id,))
            contacts = cursor.fetchall()
            cursor.execute(
                "SELECT c.id, c.contract_type, c.start_date, c.end_date, c.responsible_person, c.status, c.pdf_path FROM contracts c WHERE c.company_id=%s ORDER BY c.start_date DESC",
                (company_id,),
            )
            contracts = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження компанії: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not company:
        scoped_flash('Компанію не знайдено.', 'danger')
        return redirect(url_for('panel2', tab='companies'))

    return render_template('company_view.html', company=company, contacts=contacts, contracts=contracts)

@app.route('/panel2/contacts/new', methods=['GET', 'POST'])
@login_required
def panel2_contact_create():
    companies = []
    users = get_all_users()
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження компаній: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if request.method == 'POST':
        first_name = request.form.get('first_name', '').strip()
        last_name = request.form.get('last_name', '').strip()
        company_id = request.form.get('company_id') or None
        position = request.form.get('position')
        telegram_handle = request.form.get('telegram_handle')
        notes = request.form.get('notes')
        responsible_user_id = request.form.get('responsible_user_id') or None

        if not first_name or not last_name:
            scoped_flash('Ім\'я та прізвище є обов\'язковими.', 'warning')
            return render_template('contact_form.html', form_mode='new', contact=None, companies=companies, users=users)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO contacts (first_name, last_name, company_id, position, telegram_handle, notes, responsible_user_id) VALUES (%s,%s,%s,%s,%s,%s,%s)",
                (first_name, last_name, company_id, position, telegram_handle, notes, responsible_user_id),
            )
            new_id = cursor.lastrowid
            # optional primary phone/email
            phone = request.form.get('phone', '').strip()
            email = request.form.get('email', '').strip()
            if phone:
                cursor.execute("INSERT INTO contact_phones (contact_id, phone, type, is_primary) VALUES (%s,%s,%s,1)", (new_id, phone, 'mobile'))
            if email:
                cursor.execute("INSERT INTO contact_emails (contact_id, email, type, is_primary) VALUES (%s,%s,%s,1)", (new_id, email, 'work'))
            connection.commit()
            scoped_flash('Контакт створено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel2', tab='contacts')))
        except Error as error:
            scoped_flash(f'Помилка створення контакту: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('contact_form.html', form_mode='new', contact=None, companies=companies, users=users)


@app.route('/panel2/contacts/edit/<int:contact_id>', methods=['GET', 'POST'])
@login_required
def panel2_contact_edit(contact_id):
    contact = None
    companies = []
    users = get_all_users()
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        companies = cursor.fetchall()
        cursor.execute("SELECT * FROM contacts WHERE id = %s LIMIT 1", (contact_id,))
        contact = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження контакту: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not contact:
        scoped_flash('Контакт не знайдено.', 'danger')
        return redirect(url_for('panel2', tab='contacts'))

    if request.method == 'POST':
        first_name = request.form.get('first_name', '').strip()
        last_name = request.form.get('last_name', '').strip()
        company_id = request.form.get('company_id') or None
        position = request.form.get('position')
        telegram_handle = request.form.get('telegram_handle')
        notes = request.form.get('notes')
        responsible_user_id = request.form.get('responsible_user_id') or None
        expected_updated_at = request.form.get('expected_updated_at')

        if not first_name or not last_name:
            scoped_flash('Ім\'я та прізвище є обов\'язковими.', 'warning')
            return render_template('contact_form.html', form_mode='edit', contact=contact, companies=companies, users=users)

        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT updated_at FROM contacts WHERE id=%s LIMIT 1', (contact_id,))
            current_row = cursor.fetchone()
            if not current_row:
                scoped_flash('Контакт не знайдено.', 'danger')
                return redirect(url_for('panel2', tab='contacts'))

            current_updated_at = current_row.get('updated_at')
            if has_update_conflict(current_updated_at, expected_updated_at):
                scoped_flash('Контакт було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel2_contact_edit', contact_id=contact_id))

            cursor.execute(
                "UPDATE contacts SET first_name=%s, last_name=%s, company_id=%s, position=%s, telegram_handle=%s, notes=%s, responsible_user_id=%s WHERE id=%s AND updated_at=%s",
                (first_name, last_name, company_id, position, telegram_handle, notes, responsible_user_id, contact_id, current_updated_at),
            )
            if cursor.rowcount == 0:
                scoped_flash('Контакт було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel2_contact_edit', contact_id=contact_id))
            # update primary phone/email simply by deleting existing primary and inserting new if provided
            phone = request.form.get('phone', '').strip()
            email = request.form.get('email', '').strip()
            if phone:
                cursor.execute("DELETE FROM contact_phones WHERE contact_id=%s AND is_primary=1", (contact_id,))
                cursor.execute("INSERT INTO contact_phones (contact_id, phone, type, is_primary) VALUES (%s,%s,%s,1)", (contact_id, phone, 'mobile'))
            if email:
                cursor.execute("DELETE FROM contact_emails WHERE contact_id=%s AND is_primary=1", (contact_id,))
                cursor.execute("INSERT INTO contact_emails (contact_id, email, type, is_primary) VALUES (%s,%s,%s,1)", (contact_id, email, 'work'))
            connection.commit()
            scoped_flash('Контакт оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel2', tab='contacts')))
        except Error as error:
            scoped_flash(f'Помилка оновлення контакту: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('contact_form.html', form_mode='edit', contact=contact, companies=companies, users=users)


@app.route('/panel2/contacts/view/<int:contact_id>')
@login_required
def panel2_contact_view(contact_id):
    contact = None
    phones = []
    emails = []
    interactions = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT c.*, co.name AS company_name FROM contacts c LEFT JOIN companies co ON c.company_id=co.id WHERE c.id=%s LIMIT 1", (contact_id,))
        contact = cursor.fetchone()
        if contact:
            cursor.execute("SELECT phone, type, is_primary FROM contact_phones WHERE contact_id=%s ORDER BY is_primary DESC", (contact_id,))
            phones = cursor.fetchall()
            cursor.execute("SELECT email, type, is_primary FROM contact_emails WHERE contact_id=%s ORDER BY is_primary DESC", (contact_id,))
            emails = cursor.fetchall()
            cursor.execute("SELECT * FROM contact_interactions WHERE contact_id=%s ORDER BY interaction_at DESC", (contact_id,))
            interactions = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження контакту: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not contact:
        scoped_flash('Контакт не знайдено.', 'danger')
        return redirect(url_for('panel2', tab='contacts'))

    return render_template('contact_view.html', contact=contact, phones=phones, emails=emails, interactions=interactions)


@app.route('/panel2/contacts/<int:contact_id>/interactions/new', methods=['POST'])
@login_required
def panel2_contact_interaction_create(contact_id):
    interaction_type = request.form.get('interaction_type')
    subject = request.form.get('subject')
    details = request.form.get('details')
    interaction_at = request.form.get('interaction_at') or None
    if interaction_at:
        interaction_at = interaction_at.replace('T', ' ')
    status = request.form.get('status') or DEFAULT_INTERACTION_STATUS
    # validate interaction_type and status to avoid enum errors
    if not interaction_type or interaction_type not in ALLOWED_INTERACTION_TYPES:
        interaction_type = 'other'
    if status not in ALLOWED_INTERACTION_STATUSES:
        status = DEFAULT_INTERACTION_STATUS
    performed_by = get_current_user_id()

    # fetch company_id for contact (optional)
    company_id = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT company_id FROM contacts WHERE id=%s LIMIT 1", (contact_id,))
        row = cursor.fetchone()
        if row:
            company_id = row.get('company_id')
    except Error as error:
        scoped_flash(f"Помилка при створенні активності: {error}", 'danger')
        return redirect(url_for('panel2_contact_view', contact_id=contact_id))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        if interaction_at:
            cursor.execute(
                "INSERT INTO contact_interactions (contact_id, company_id, performed_by, interaction_type, subject, details, interaction_at, status) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
                (contact_id, company_id, performed_by, interaction_type, subject, details, interaction_at, status),
            )
        else:
            cursor.execute(
                "INSERT INTO contact_interactions (contact_id, company_id, performed_by, interaction_type, subject, details, status) VALUES (%s,%s,%s,%s,%s,%s,%s)",
                (contact_id, company_id, performed_by, interaction_type, subject, details, status),
            )
        connection.commit()
        scoped_flash('Активність додана.', 'success')
    except Error as error:
        scoped_flash(f"Помилка збереження активності: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(get_post_save_redirect(url_for('panel2_contact_view', contact_id=contact_id)))


@app.route('/panel2/interactions/edit/<int:interaction_id>', methods=['GET', 'POST'])
@login_required
def panel2_interaction_edit(interaction_id):
    interaction = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT * FROM contact_interactions WHERE id=%s LIMIT 1", (interaction_id,))
        interaction = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження активності: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not interaction:
        scoped_flash('Активність не знайдена.', 'danger')
        return redirect(url_for('panel2', tab='contacts'))

    if request.method == 'POST':
        interaction_type = request.form.get('interaction_type')
        subject = request.form.get('subject')
        details = request.form.get('details')
        interaction_at = request.form.get('interaction_at') or None
        if interaction_at:
            interaction_at = interaction_at.replace('T', ' ')
        status = request.form.get('status') or DEFAULT_INTERACTION_STATUS
        expected_updated_at = request.form.get('expected_updated_at')
        if not interaction_type or interaction_type not in ALLOWED_INTERACTION_TYPES:
            interaction_type = 'other'
        if status not in ALLOWED_INTERACTION_STATUSES:
            status = DEFAULT_INTERACTION_STATUS

        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT updated_at FROM contact_interactions WHERE id=%s LIMIT 1', (interaction_id,))
            current_row = cursor.fetchone()
            if not current_row:
                scoped_flash('Активність не знайдена.', 'danger')
                return redirect(url_for('panel2', tab='contacts'))

            current_updated_at = current_row.get('updated_at')
            if has_update_conflict(current_updated_at, expected_updated_at):
                scoped_flash('Активність було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel2_interaction_edit', interaction_id=interaction_id))

            if interaction_at:
                cursor.execute(
                    "UPDATE contact_interactions SET interaction_type=%s, subject=%s, details=%s, interaction_at=%s, status=%s WHERE id=%s AND updated_at=%s",
                    (interaction_type, subject, details, interaction_at, status, interaction_id, current_updated_at),
                )
            else:
                cursor.execute(
                    "UPDATE contact_interactions SET interaction_type=%s, subject=%s, details=%s, status=%s WHERE id=%s AND updated_at=%s",
                    (interaction_type, subject, details, status, interaction_id, current_updated_at),
                )
            if cursor.rowcount == 0:
                scoped_flash('Активність було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel2_interaction_edit', interaction_id=interaction_id))
            connection.commit()
            scoped_flash('Активність оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel2_contact_view', contact_id=interaction.get('contact_id'))))
        except Error as error:
            scoped_flash(f"Помилка оновлення активності: {error}", 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('interaction_form.html', interaction=interaction)


@app.route('/panel2/companies/new', methods=['GET', 'POST'])
@login_required
def panel2_company_create():
    users = get_all_users()
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        full_name = request.form.get('full_name')
        short_name = request.form.get('short_name')
        edrpou = request.form.get('edrpou')
        legal_form = request.form.get('legal_form')
        reg_address = request.form.get('reg_address')
        actual_address = request.form.get('actual_address')
        registration_date = request.form.get('registration_date') or None
        company_status = request.form.get('company_status')
        charter_capital = request.form.get('charter_capital') or None
        charter_capital_currency = request.form.get('charter_capital_currency')
        kved_primary = request.form.get('kved_primary')
        kved_additional = request.form.get('kved_additional')
        director_name = request.form.get('director_name')
        founders = request.form.get('founders')
        founders_shares = request.form.get('founders_shares')
        contact_phone = request.form.get('contact_phone')
        contact_email = request.form.get('contact_email')
        website = request.form.get('website')
        tax_is_vat = 1 if request.form.get('tax_is_vat') else 0
        tax_is_single = 1 if request.form.get('tax_is_single') else 0
        iban = request.form.get('iban')
        bank_name = request.form.get('bank_name')
        bank_mfo = request.form.get('bank_mfo')
        has_seal = 1 if request.form.get('has_seal') else 0
        logo_path = request.form.get('logo_path')
        responsible_user_id = request.form.get('responsible_user_id') or None

        company = {
            'name': name,
            'full_name': full_name,
            'short_name': short_name,
            'edrpou': edrpou,
            'legal_form': legal_form,
            'reg_address': reg_address,
            'actual_address': actual_address,
            'registration_date': registration_date,
            'company_status': company_status,
            'charter_capital': charter_capital,
            'charter_capital_currency': charter_capital_currency,
            'kved_primary': kved_primary,
            'kved_additional': kved_additional,
            'director_name': director_name,
            'founders': founders,
            'founders_shares': founders_shares,
            'contact_phone': contact_phone,
            'contact_email': contact_email,
            'website': website,
            'tax_is_vat': tax_is_vat,
            'tax_is_single': tax_is_single,
            'iban': iban,
            'bank_name': bank_name,
            'bank_mfo': bank_mfo,
            'has_seal': has_seal,
            'logo_path': logo_path,
            'responsible_user_id': responsible_user_id,
        }

        if not name:
            scoped_flash('Назва компанії обов\'язкова.', 'warning')
            return render_template('company_form.html', form_mode='new', company=company, users=users)

        required_fields = {
            'Юридична адреса': reg_address,
            'Фактична адреса': actual_address,
            'Телефон': contact_phone,
            'Email': contact_email,
        }
        missing = [label for label, value in required_fields.items() if not value or not value.strip()]
        if missing:
            scoped_flash(f"Заповніть обов'язкові поля: {', '.join(missing)}.", 'warning')
            return render_template('company_form.html', form_mode='new', company=company, users=users)

        date_errors = collect_date_validation_errors((('Дата реєстрації', registration_date),))
        if date_errors:
            for message in date_errors:
                scoped_flash(message, 'warning')
            return render_template('company_form.html', form_mode='new', company=company, users=users)
        registration_date = normalize_form_date(registration_date)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO companies (name, full_name, short_name, edrpou, legal_form, reg_address, actual_address, registration_date, company_status, charter_capital, charter_capital_currency, kved_primary, kved_additional, director_name, founders, founders_shares, contact_phone, contact_email, website, tax_is_vat, tax_is_single, iban, bank_name, bank_mfo, has_seal, logo_path, responsible_user_id) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                (name, full_name, short_name, edrpou, legal_form, reg_address, actual_address, registration_date, company_status, charter_capital or None, charter_capital_currency, kved_primary, kved_additional, director_name, founders, founders_shares, contact_phone, contact_email, website, tax_is_vat, tax_is_single, iban, bank_name, bank_mfo, has_seal, logo_path, responsible_user_id),
            )
            connection.commit()
            scoped_flash('Компанію створено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel2', tab='companies')))
        except Error as error:
            scoped_flash(f'Помилка створення компанії: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('company_form.html', form_mode='new', company=None, users=users)


@app.route('/panel2/companies/edit/<int:company_id>', methods=['GET', 'POST'])
@login_required
def panel2_company_edit(company_id):
    company = None
    users = get_all_users()
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT * FROM companies WHERE id=%s LIMIT 1", (company_id,))
        company = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження компанії: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not company:
        scoped_flash('Компанію не знайдено.', 'danger')
        return redirect(url_for('panel2', tab='companies'))

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        full_name = request.form.get('full_name')
        short_name = request.form.get('short_name')
        edrpou = request.form.get('edrpou')
        legal_form = request.form.get('legal_form')
        reg_address = request.form.get('reg_address')
        actual_address = request.form.get('actual_address')
        registration_date = request.form.get('registration_date')
        company_status = request.form.get('company_status')
        charter_capital = request.form.get('charter_capital')
        charter_capital_currency = request.form.get('charter_capital_currency')
        kved_primary = request.form.get('kved_primary')
        kved_additional = request.form.get('kved_additional')
        director_name = request.form.get('director_name')
        founders = request.form.get('founders')
        founders_shares = request.form.get('founders_shares')
        contact_phone = request.form.get('contact_phone')
        contact_email = request.form.get('contact_email')
        website = request.form.get('website')
        tax_is_vat = 1 if request.form.get('tax_is_vat') else 0
        tax_is_single = 1 if request.form.get('tax_is_single') else 0
        iban = request.form.get('iban')
        bank_name = request.form.get('bank_name')
        bank_mfo = request.form.get('bank_mfo')
        has_seal = 1 if request.form.get('has_seal') else 0
        logo_path = request.form.get('logo_path')
        responsible_user_id = request.form.get('responsible_user_id') or None
        expected_updated_at = request.form.get('expected_updated_at')

        company = {
            'id': company['id'],
            'name': name,
            'full_name': full_name,
            'short_name': short_name,
            'edrpou': edrpou,
            'legal_form': legal_form,
            'reg_address': reg_address,
            'actual_address': actual_address,
            'registration_date': registration_date,
            'company_status': company_status,
            'charter_capital': charter_capital,
            'charter_capital_currency': charter_capital_currency,
            'kved_primary': kved_primary,
            'kved_additional': kved_additional,
            'director_name': director_name,
            'founders': founders,
            'founders_shares': founders_shares,
            'contact_phone': contact_phone,
            'contact_email': contact_email,
            'website': website,
            'tax_is_vat': tax_is_vat,
            'tax_is_single': tax_is_single,
            'iban': iban,
            'bank_name': bank_name,
            'bank_mfo': bank_mfo,
            'has_seal': has_seal,
            'logo_path': logo_path,
            'responsible_user_id': responsible_user_id,
        }

        if not name:
            scoped_flash('Назва компанії обов\'язкова.', 'warning')
            return render_template('company_form.html', form_mode='edit', company=company, users=users)

        required_fields = {
            'Юридична адреса': reg_address,
            'Фактична адреса': actual_address,
            'Телефон': contact_phone,
            'Email': contact_email,
        }
        missing = [label for label, value in required_fields.items() if not value or not value.strip()]
        if missing:
            scoped_flash(f"Заповніть обов'язкові поля: {', '.join(missing)}.", 'warning')
            return render_template('company_form.html', form_mode='edit', company=company, users=users)

        date_errors = collect_date_validation_errors((('Дата реєстрації', registration_date),))
        if date_errors:
            for message in date_errors:
                scoped_flash(message, 'warning')
            return render_template('company_form.html', form_mode='edit', company=company, users=users)
        registration_date = normalize_form_date(registration_date)

        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT updated_at FROM companies WHERE id=%s LIMIT 1', (company_id,))
            current_row = cursor.fetchone()
            if not current_row:
                scoped_flash('Компанію не знайдено.', 'danger')
                return redirect(url_for('panel2', tab='companies'))

            current_updated_at = current_row.get('updated_at')
            if has_update_conflict(current_updated_at, expected_updated_at):
                scoped_flash('Компанію було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel2_company_edit', company_id=company_id))

            cursor.execute(
                "UPDATE companies SET name=%s, full_name=%s, short_name=%s, edrpou=%s, legal_form=%s, reg_address=%s, actual_address=%s, registration_date=%s, company_status=%s, charter_capital=%s, charter_capital_currency=%s, kved_primary=%s, kved_additional=%s, director_name=%s, founders=%s, founders_shares=%s, contact_phone=%s, contact_email=%s, website=%s, tax_is_vat=%s, tax_is_single=%s, iban=%s, bank_name=%s, bank_mfo=%s, has_seal=%s, logo_path=%s, responsible_user_id=%s WHERE id=%s AND updated_at=%s",
                (name, full_name, short_name, edrpou, legal_form, reg_address, actual_address, registration_date, company_status, charter_capital or None, charter_capital_currency, kved_primary, kved_additional, director_name, founders, founders_shares, contact_phone, contact_email, website, tax_is_vat, tax_is_single, iban, bank_name, bank_mfo, has_seal, logo_path, responsible_user_id, company_id, current_updated_at),
            )
            if cursor.rowcount == 0:
                scoped_flash('Компанію було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
                return redirect(url_for('panel2_company_edit', company_id=company_id))
            connection.commit()
            scoped_flash('Компанію оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('panel2', tab='companies')))
        except Error as error:
            scoped_flash(f'Помилка оновлення компанії: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    contacts = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT * FROM companies WHERE id=%s LIMIT 1", (company_id,))
        company = cursor.fetchone()
        if company:
            cursor.execute("SELECT id, first_name, last_name, position FROM contacts WHERE company_id=%s ORDER BY last_name, first_name", (company_id,))
            contacts = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження компанії: {error}", 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not company:
        scoped_flash('Компанію не знайдено.', 'danger')
        return redirect(url_for('panel2', tab='companies'))

    return render_template('company_form.html', form_mode='edit', company=company, users=users)


@app.route("/users")
@app.route("/users")
@login_required
@admin_required
def manage_users():
    users = get_all_users()
    return render_template("manage_users.html", users=users)


@app.route("/users/new", methods=["GET", "POST"])
@login_required
@admin_required
def new_user():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        first_name = request.form.get("first_name", "").strip()
        last_name = request.form.get("last_name", "").strip()
        email = request.form.get("email", "").strip()
        password = request.form.get("password", "")
        role = request.form.get("role", "user")
        status = request.form.get("status", "active")

        if not username or not first_name or not last_name or not email or not password:
            scoped_flash("Будь ласка, заповніть всі обов'язкові поля.", "warning")
            return render_template("user_form.html", form_mode="new", user=None)

        hashed_password = generate_password_hash(password)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO users (username, first_name, last_name, email, password, status, role, must_change_password) VALUES (%s, %s, %s, %s, %s, %s, %s, 1)",
                (username, first_name, last_name, email, hashed_password, status, role),
            )
            connection.commit()
            scoped_flash("Користувача успішно додано.", "success")
            return redirect(get_post_save_redirect(url_for("manage_users")))
        except Error as error:
            scoped_flash(f"Помилка створення користувача: {error}", "danger")
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template("user_form.html", form_mode="new", user=None)


@app.route("/users/edit/<int:user_id>", methods=["GET", "POST"])
@login_required
@admin_required
def edit_user(user_id):
    user = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, username, first_name, last_name, email, status, role, must_change_password FROM users WHERE id = %s LIMIT 1",
            (user_id,),
        )
        user = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження користувача: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not user:
        scoped_flash("Користувача не знайдено.", "danger")
        return redirect(url_for("manage_users"))

    if request.method == "POST":
        first_name = request.form.get("first_name", "").strip()
        last_name = request.form.get("last_name", "").strip()
        email = request.form.get("email", "").strip()
        role = request.form.get("role", "user")
        status = request.form.get("status", "active")
        password = request.form.get("password", "")

        if not first_name or not last_name or not email:
            scoped_flash("Будь ласка, заповніть всі обов'язкові поля.", "warning")
            return render_template("user_form.html", form_mode="edit", user=user)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            if password:
                hashed_password = generate_password_hash(password)
                cursor.execute(
                    "UPDATE users SET first_name = %s, last_name = %s, email = %s, status = %s, role = %s, password = %s, must_change_password = 1 WHERE id = %s",
                    (first_name, last_name, email, status, role, hashed_password, user_id),
                )
            else:
                cursor.execute(
                    "UPDATE users SET first_name = %s, last_name = %s, email = %s, status = %s, role = %s WHERE id = %s",
                    (first_name, last_name, email, status, role, user_id),
                )
            connection.commit()
            scoped_flash("Користувача успішно оновлено.", "success")
            return redirect(get_post_save_redirect(url_for("manage_users")))
        except Error as error:
            scoped_flash(f"Помилка оновлення користувача: {error}", "danger")
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template("user_form.html", form_mode="edit", user=user)


def get_active_users():
    users = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT username, first_name, last_name FROM users WHERE status = 'active' ORDER BY first_name, last_name"
        )
        users = cursor.fetchall()
    except Error:
        users = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return users


def get_all_users():
    users = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, username, first_name, last_name, email, status, role, must_change_password FROM users ORDER BY role DESC, username"
        )
        users = cursor.fetchall()
    except Error:
        users = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return users

# Allowed interaction/activity types and statuses
ALLOWED_INTERACTION_TYPES = {"call", "meeting", "email", "task", "reminder", "note", "other"}
ALLOWED_INTERACTION_STATUSES = {"planned", "done"}
DEFAULT_INTERACTION_STATUS = "planned"


def parse_assignees(assignees_text):
    return [assignee.strip() for assignee in (assignees_text or "").split(",") if assignee.strip()]


def get_current_user_id():
    current_user_id = session.get("user_id")
    try:
        return int(current_user_id)
    except (TypeError, ValueError):
        return None


def user_can_access_ticket(ticket):
    if session.get("role") == "admin":
        return True

    if ticket.get("created_by") == session.get("user_id"):
        return True

    username = session.get("username")
    assignees = parse_assignees(ticket.get("assignees"))
    return username in assignees


def user_can_edit_ticket(ticket):
    if session.get("role") == "admin":
        return True

    return ticket.get("created_by") == session.get("user_id")


def user_can_change_status(ticket):
    """Return True if the current user may change the ticket status.

    Admins, the ticket author, and any assignee may change status.
    """
    if session.get("role") == "admin":
        return True

    if ticket.get("created_by") == session.get("user_id"):
        return True

    username = session.get("username")
    assignees = parse_assignees(ticket.get("assignees"))
    return username in assignees


def user_can_delete_ticket(ticket):
    return ticket.get("created_by") == session.get("user_id")


def user_can_delete_attachment(ticket):
    if session.get("role") == "admin":
        return True

    if ticket.get("created_by") == session.get("user_id"):
        return True

    username = session.get("username")
    assignees = parse_assignees(ticket.get("assignees"))
    return username in assignees


def remove_uploaded_file(filename):
    if not filename:
        return
    filename = os.path.basename(filename)
    file_path = os.path.join(UPLOAD_FOLDER, filename)
    try:
        if os.path.exists(file_path):
            os.remove(file_path)
    except OSError:
        pass


def get_ticket_comments(ticket_id):
    comments = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT c.comment, c.created_at, u.username, u.first_name, u.last_name "
            "FROM ticket_comments c "
            "LEFT JOIN users u ON c.created_by = u.id "
            "WHERE c.ticket_id = %s ORDER BY c.created_at DESC",
            (ticket_id,),
        )
        comments = cursor.fetchall()
    except Error:
        comments = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return comments


@app.route("/panel1/create", methods=["GET", "POST"])
@login_required
def panel1_create():
    users = get_active_users()
    selected_assignees = []
    view = request.args.get("view", "table")

    if request.method == "POST":
        title = request.form.get("title", "").strip()
        description = request.form.get("description", "").strip()
        assignees = request.form.getlist("assignees")
        priority = request.form.get("priority", "Normal")
        comment_text = request.form.get("comment", "").strip()
        view = request.form.get("view", view) or "table"

        selected_assignees = assignees
        assignees_text = ", ".join(assignees) if assignees else None

        if not title:
            scoped_flash("Будь ласка, введіть тему тікета.", "warning")
            return render_template("create_ticket.html", users=users, selected_assignees=selected_assignees, view=view)

        files = request.files.getlist("attachments")
        saved_files = []
        for uploaded_file in files:
            if uploaded_file and uploaded_file.filename:
                filename = secure_filename(uploaded_file.filename)
                target_path = os.path.join(UPLOAD_FOLDER, filename)
                uploaded_file.save(target_path)
                saved_files.append(filename)

        attachments = ", ".join(saved_files) if saved_files else None

        current_user_id = get_current_user_id()
        if current_user_id is None:
            scoped_flash("Неможливо створити задачу: невідомий користувач.", "danger")
            return redirect(url_for("login"))

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO tickets (title, description, assignees, priority, status, attachments, created_by) VALUES (%s, %s, %s, %s, 'New', %s, %s)",
                (title, description, assignees_text, priority, attachments, current_user_id),
            )
            ticket_id = cursor.lastrowid
            if comment_text:
                cursor.execute(
                    "INSERT INTO ticket_comments (ticket_id, comment, created_by) VALUES (%s, %s, %s)",
                    (ticket_id, comment_text, session["user_id"]),
                )
            connection.commit()
            return redirect(get_post_save_redirect(url_for("panel1", view=view)))
        except Error as error:
            scoped_flash(f"Помилка створення тікета: {error}", "danger")
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template("create_ticket.html", users=users, selected_assignees=selected_assignees, view=view)


@app.route("/panel1/copy/<int:ticket_id>")
@login_required
def panel1_copy(ticket_id):
    view = request.args.get("view", "table")
    old_ticket = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, title, description, assignees, priority, attachments, created_by FROM tickets WHERE id = %s LIMIT 1",
            (ticket_id,),
        )
        old_ticket = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка копіювання тікета: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not old_ticket:
        scoped_flash("Тікет не знайдено.", "danger")
        return redirect(url_for("panel1", view=view))

    if not user_can_access_ticket(old_ticket):
        scoped_flash("Недостатньо прав для копіювання цього тікета.", "danger")
        return redirect(url_for("panel1", view=view))

    current_user_id = get_current_user_id()
    if current_user_id is None:
        scoped_flash("Неможливо копіювати тікет: невідомий користувач.", "danger")
        return redirect(url_for("login"))

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        new_title = f"Копія: {old_ticket['title']}"
        cursor.execute(
            "INSERT INTO tickets (title, description, assignees, priority, status, attachments, created_by) VALUES (%s, %s, %s, %s, 'New', %s, %s)",
            (new_title, old_ticket['description'], old_ticket['assignees'], old_ticket['priority'], old_ticket['attachments'], current_user_id),
        )
        connection.commit()
        new_id = cursor.lastrowid
        return redirect(url_for("panel1_edit", ticket_id=new_id, view=request.args.get("view", "table")))
    except Error as error:
        scoped_flash(f"Помилка копіювання тікета: {error}", "danger")
        return redirect(url_for("panel1", view=view))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


@app.route("/panel1/edit/<int:ticket_id>", methods=["GET", "POST"])
@login_required
def panel1_edit(ticket_id):
    view = request.args.get("view", "table")
    ticket = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, title, description, assignees, priority, status, attachments, created_by, updated_at FROM tickets WHERE id = %s LIMIT 1",
            (ticket_id,),
        )
        ticket = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження тікета: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not ticket:
        scoped_flash("Тікет не знайдено.", "danger")
        return redirect(url_for("panel1", view=view))

    if not user_can_access_ticket(ticket):
        scoped_flash("Недостатньо прав для доступу до цього тікета.", "danger")
        return redirect(url_for("panel1", view=view))

    users = get_active_users()
    selected_assignees = [a.strip() for a in (ticket["assignees"] or "").split(",") if a.strip()]

    can_edit = user_can_edit_ticket(ticket)
    can_change_status = user_can_change_status(ticket)

    comment_text = ""
    if request.method == "POST":
        # permissions
        can_edit = user_can_edit_ticket(ticket)
        can_change_status = user_can_change_status(ticket)

        title = request.form.get("title", "").strip()
        description = request.form.get("description", "").strip()
        assignees = request.form.getlist("assignees")
        priority = request.form.get("priority", "Normal")
        status = request.form.get("status", "New")
        comment_text = request.form.get("comment", "").strip()
        expected_updated_at = request.form.get("expected_updated_at")

        # If user has full edit rights (author/admin) — allow full update
        if can_edit:
            selected_assignees = assignees
            assignees_text = ", ".join(assignees) if assignees else None

            if not title:
                scoped_flash("Будь ласка, введіть тему тікета.", "warning")
                comments = get_ticket_comments(ticket_id)
                return render_template(
                    "edit_ticket.html",
                    ticket=ticket,
                    users=users,
                    selected_assignees=selected_assignees,
                    comments=comments,
                    can_edit=can_edit,
                    can_change_status=can_change_status,
                    can_delete_ticket=user_can_delete_ticket(ticket),
                    can_delete_attachment=user_can_delete_attachment(ticket),
                    view=view,
                )

            files = request.files.getlist("attachments")
            saved_files = []
            for uploaded_file in files:
                if uploaded_file and uploaded_file.filename:
                    filename = secure_filename(uploaded_file.filename)
                    target_path = os.path.join(UPLOAD_FOLDER, filename)
                    uploaded_file.save(target_path)
                    saved_files.append(filename)

            existing_attachments = ticket["attachments"] or ""
            existing_files = [f.strip() for f in existing_attachments.split(",") if f.strip()]
            attachments = ", ".join(existing_files + saved_files) if (existing_files or saved_files) else None

            try:
                connection = get_db_connection()
                cursor = connection.cursor(dictionary=True)
                cursor.execute("SELECT updated_at FROM tickets WHERE id = %s LIMIT 1", (ticket_id,))
                current_row = cursor.fetchone()
                if not current_row:
                    scoped_flash("Тікет не знайдено.", "danger")
                    return redirect(url_for("panel1", view=view))

                current_updated_at = current_row.get("updated_at")
                if has_update_conflict(current_updated_at, expected_updated_at):
                    scoped_flash("Тікет було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.", "warning")
                    return redirect(url_for("panel1_edit", ticket_id=ticket_id, view=view))

                cursor.execute(
                    "UPDATE tickets SET title = %s, description = %s, assignees = %s, priority = %s, status = %s, attachments = %s WHERE id = %s AND updated_at = %s",
                    (title, description, ", ".join(assignees) if assignees else None, priority, status, attachments, ticket_id, current_updated_at),
                )
                if cursor.rowcount == 0:
                    scoped_flash("Тікет було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.", "warning")
                    return redirect(url_for("panel1_edit", ticket_id=ticket_id, view=view))
                if comment_text:
                    cursor.execute(
                        "INSERT INTO ticket_comments (ticket_id, comment, created_by) VALUES (%s, %s, %s)",
                        (ticket_id, comment_text, session["user_id"]),
                    )
                connection.commit()
                scoped_flash("Тікет успішно оновлено.", "success")
                return redirect(get_post_save_redirect(url_for("panel1", view=view)))
            except Error as error:
                scoped_flash(f"Помилка оновлення тікета: {error}", "danger")
            finally:
                if cursor:
                    cursor.close()
                if connection:
                    connection.close()

        # If user is only allowed to change status (assignee), apply status-only update
        elif can_change_status:
            # Allow assignees to change status, add comments, and upload attachments
            files = request.files.getlist("attachments")
            saved_files = []
            for uploaded_file in files:
                if uploaded_file and uploaded_file.filename:
                    filename = secure_filename(uploaded_file.filename)
                    target_path = os.path.join(UPLOAD_FOLDER, filename)
                    uploaded_file.save(target_path)
                    saved_files.append(filename)

            try:
                connection = get_db_connection()
                cursor = connection.cursor(dictionary=True)
                cursor.execute("SELECT updated_at FROM tickets WHERE id = %s LIMIT 1", (ticket_id,))
                current_row = cursor.fetchone()
                if not current_row:
                    scoped_flash("Тікет не знайдено.", "danger")
                    return redirect(url_for("panel1", view=view))

                current_updated_at = current_row.get("updated_at")
                if has_update_conflict(current_updated_at, expected_updated_at):
                    scoped_flash("Тікет було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.", "warning")
                    return redirect(url_for("panel1_edit", ticket_id=ticket_id, view=view))

                # If new files were uploaded, merge with existing attachments
                if saved_files:
                    existing_attachments = ticket["attachments"] or ""
                    existing_files = [f.strip() for f in existing_attachments.split(",") if f.strip()]
                    attachments = ", ".join(existing_files + saved_files) if (existing_files or saved_files) else None
                    cursor.execute(
                        "UPDATE tickets SET status = %s, attachments = %s WHERE id = %s AND updated_at = %s",
                        (status, attachments, ticket_id, current_updated_at),
                    )
                else:
                    cursor.execute(
                        "UPDATE tickets SET status = %s WHERE id = %s AND updated_at = %s",
                        (status, ticket_id, current_updated_at),
                    )
                if cursor.rowcount == 0:
                    scoped_flash("Тікет було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.", "warning")
                    return redirect(url_for("panel1_edit", ticket_id=ticket_id, view=view))

                if comment_text:
                    cursor.execute(
                        "INSERT INTO ticket_comments (ticket_id, comment, created_by) VALUES (%s, %s, %s)",
                        (ticket_id, comment_text, session["user_id"]),
                    )
                connection.commit()
                scoped_flash("Статус тікета оновлено.", "success")
                return redirect(get_post_save_redirect(url_for("panel1", view=view)))
            except Error as error:
                scoped_flash(f"Помилка оновлення статусу тікета: {error}", "danger")
            finally:
                if cursor:
                    cursor.close()
                if connection:
                    connection.close()

        else:
            scoped_flash("Недостатньо прав для оновлення цього тікета.", "danger")
            return redirect(url_for("panel1", view=view))

    comments = get_ticket_comments(ticket_id)
    return render_template(
        "edit_ticket.html",
        ticket=ticket,
        users=users,
        selected_assignees=selected_assignees,
        comments=comments,
        can_edit=can_edit,
        can_change_status=can_change_status,
        can_delete_ticket=user_can_delete_ticket(ticket),
        can_delete_attachment=user_can_delete_attachment(ticket),
        view=view,
    )


@app.route("/panel1/view/<int:ticket_id>", methods=["GET", "POST"])
@login_required
def panel1_view(ticket_id):
    view = request.args.get("view", "table")
    ticket = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT t.id, t.title, t.description, t.assignees, t.priority, t.status, t.attachments, t.created_at, t.created_by, u.first_name AS author_first_name, u.last_name AS author_last_name "
            "FROM tickets t "
            "LEFT JOIN users u ON t.created_by = u.id "
            "WHERE t.id = %s LIMIT 1",
            (ticket_id,),
        )
        ticket = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка завантаження тікета: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not ticket or not user_can_access_ticket(ticket):
        scoped_flash("Тікет не знайдено або доступ заборонено.", "danger")
        return redirect(url_for("panel1", view=view))

    if request.method == "POST":
        comment_text = request.form.get("comment", "").strip()
        if not comment_text:
            scoped_flash("Будь ласка, введіть коментар.", "warning")
        else:
            try:
                connection = get_db_connection()
                cursor = connection.cursor()
                cursor.execute(
                    "INSERT INTO ticket_comments (ticket_id, comment, created_by) VALUES (%s, %s, %s)",
                    (ticket_id, comment_text, session["user_id"]),
                )
                connection.commit()
                scoped_flash("Коментар додано.", "success")
                return redirect(url_for("panel1_view", ticket_id=ticket_id, view=view))
            except Error as error:
                scoped_flash(f"Помилка додавання коментаря: {error}", "danger")
            finally:
                if cursor:
                    cursor.close()
                if connection:
                    connection.close()

    comments = get_ticket_comments(ticket_id)
    return render_template(
        "view_ticket.html",
        ticket=ticket,
        comments=comments,
        can_edit=user_can_edit_ticket(ticket),
        can_change_status=user_can_change_status(ticket),
        can_delete_ticket=user_can_delete_ticket(ticket),
        can_delete_attachment=user_can_delete_attachment(ticket),
        view=view,
    )


@app.route("/panel1/delete/<int:ticket_id>", methods=["POST"])
@login_required
def panel1_delete(ticket_id):
    view = request.args.get("view", "table")
    ticket = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, attachments, created_by FROM tickets WHERE id = %s LIMIT 1",
            (ticket_id,),
        )
        ticket = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка видалення тікета: {error}", "danger")
        return redirect(url_for("panel1", view=view))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not ticket:
        scoped_flash("Тікет не знайдено.", "danger")
        return redirect(url_for("panel1", view=view))

    if not user_can_delete_ticket(ticket):
        scoped_flash("Недостатньо прав для видалення цього тікета.", "danger")
        return redirect(url_for("panel1", view=view))

    try:
        if ticket.get("attachments"):
            existing_files = [f.strip() for f in ticket["attachments"].split(",") if f.strip()]
            for filename in existing_files:
                remove_uploaded_file(filename)

        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute("DELETE FROM tickets WHERE id = %s", (ticket_id,))
        connection.commit()
        scoped_flash("Тікет успішно видалено.", "success")
    except Error as error:
        scoped_flash(f"Помилка видалення тікета: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(url_for("panel1", view=view))


@app.route("/panel1/delete-attachment/<int:ticket_id>", methods=["POST"])
@login_required
def panel1_delete_attachment(ticket_id):
    view = request.args.get("view", "table")
    filename = request.form.get("filename", "").strip()
    redirect_url = request.form.get("redirect_url") or url_for("panel1_view", ticket_id=ticket_id, view=view)

    ticket = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT id, attachments, created_by, assignees FROM tickets WHERE id = %s LIMIT 1",
            (ticket_id,),
        )
        ticket = cursor.fetchone()
    except Error as error:
        scoped_flash(f"Помилка видалення файлу: {error}", "danger")
        return redirect(redirect_url)
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not ticket:
        scoped_flash("Тікет не знайдено.", "danger")
        return redirect(redirect_url)

    if not filename:
        scoped_flash("Файл не вказано.", "warning")
        return redirect(redirect_url)

    if not user_can_delete_attachment(ticket):
        scoped_flash("Недостатньо прав для видалення вкладення.", "danger")
        return redirect(redirect_url)

    existing_files = [f.strip() for f in (ticket.get("attachments") or "").split(",") if f.strip()]
    if filename not in existing_files:
        scoped_flash("Файл не знайдено серед вкладень.", "danger")
        return redirect(redirect_url)

    try:
        existing_files = [f for f in existing_files if f != filename]
        attachments = ", ".join(existing_files) if existing_files else None

        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute(
            "UPDATE tickets SET attachments = %s WHERE id = %s",
            (attachments, ticket_id),
        )
        connection.commit()
        remove_uploaded_file(filename)
        scoped_flash("Файл успішно видалено.", "success")
    except Error as error:
        scoped_flash(f"Помилка видалення файлу: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(redirect_url)


@app.route('/products')
@login_required
def products_list():
    ensure_products_default_price_column_exists()
    products = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            "SELECT p.*, c.name AS manufacturer_name FROM products p LEFT JOIN companies c ON p.manufacturer_id = c.id ORDER BY p.name"
        )
        products = cursor.fetchall()
    except Error as error:
        scoped_flash(f"Помилка завантаження каталогу препаратів: {error}", "danger")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('products_list.html', products=products)


@app.route('/products/create', methods=['GET', 'POST'])
@login_required
def products_create():
    ensure_products_default_price_column_exists()
    manufacturers = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute("SELECT id, name FROM companies ORDER BY name")
        manufacturers = cursor.fetchall()
    except Error:
        manufacturers = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        international_name = request.form.get('international_name') or None
        manufacturer_id = request.form.get('manufacturer_id') or None
        manufacturer_name = request.form.get('manufacturer_name') or None
        form = request.form.get('form') or None
        dosage = request.form.get('dosage') or None
        packaging = request.form.get('packaging') or None
        barcode = request.form.get('barcode') or None
        registration_number = request.form.get('registration_number') or None
        storage_temperature = request.form.get('storage_temperature') or None
        default_price_raw = request.form.get('default_price') or '0'
        notes = request.form.get('notes') or None

        if not name:
            scoped_flash('Будь ласка, вкажіть назву препарату.', 'warning')
            return render_template('product_form.html', product=None, manufacturers=manufacturers)

        try:
            default_price = float(default_price_raw)
        except (TypeError, ValueError):
            scoped_flash('Невірний формат дефолтної ціни.', 'warning')
            return render_template('product_form.html', product=None, manufacturers=manufacturers)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                "INSERT INTO products (name, international_name, manufacturer_id, manufacturer_name, form, dosage, packaging, barcode, registration_number, storage_temperature, default_price, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
                (name, international_name, manufacturer_id or None, manufacturer_name, form, dosage, packaging, barcode, registration_number, storage_temperature, default_price, notes),
            )
            connection.commit()
            scoped_flash('Препарат успішно додано.', 'success')
            return redirect(get_post_save_redirect(url_for('products_list')))
        except Error as error:
            scoped_flash(f'Помилка додавання препарату: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('product_form.html', product=None, manufacturers=manufacturers)


@app.route('/products/edit/<int:product_id>', methods=['GET', 'POST'])
@login_required
def products_edit(product_id):
    ensure_products_default_price_column_exists()
    product = None
    manufacturers = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT * FROM products WHERE id = %s LIMIT 1', (product_id,))
        product = cursor.fetchone()
        cursor.execute('SELECT id, name FROM companies ORDER BY name')
        manufacturers = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження препарату: {error}', 'danger')
        return redirect(url_for('products_list'))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not product:
        scoped_flash('Препарат не знайдено.', 'danger')
        return redirect(url_for('products_list'))

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        international_name = request.form.get('international_name') or None
        manufacturer_id = request.form.get('manufacturer_id') or None
        manufacturer_name = request.form.get('manufacturer_name') or None
        form = request.form.get('form') or None
        dosage = request.form.get('dosage') or None
        packaging = request.form.get('packaging') or None
        barcode = request.form.get('barcode') or None
        registration_number = request.form.get('registration_number') or None
        storage_temperature = request.form.get('storage_temperature') or None
        default_price_raw = request.form.get('default_price') or '0'
        notes = request.form.get('notes') or None

        if not name:
            scoped_flash('Будь ласка, вкажіть назву препарату.', 'warning')
            return render_template('product_form.html', product=product, manufacturers=manufacturers)

        try:
            default_price = float(default_price_raw)
        except (TypeError, ValueError):
            scoped_flash('Невірний формат дефолтної ціни.', 'warning')
            return render_template('product_form.html', product=product, manufacturers=manufacturers)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                'UPDATE products SET name=%s, international_name=%s, manufacturer_id=%s, manufacturer_name=%s, form=%s, dosage=%s, packaging=%s, barcode=%s, registration_number=%s, storage_temperature=%s, default_price=%s, notes=%s WHERE id=%s',
                (name, international_name, manufacturer_id or None, manufacturer_name, form, dosage, packaging, barcode, registration_number, storage_temperature, default_price, notes, product_id),
            )
            connection.commit()
            scoped_flash('Препарат оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('products_list')))
        except Error as error:
            scoped_flash(f'Помилка оновлення препарату: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('product_form.html', product=product, manufacturers=manufacturers)


@app.route('/products/view/<int:product_id>')
@login_required
def products_view(product_id):
    ensure_products_default_price_column_exists()
    product = None
    batches = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT * FROM products WHERE id = %s LIMIT 1', (product_id,))
        product = cursor.fetchone()
        cursor.execute('SELECT * FROM batches WHERE product_id = %s ORDER BY expiry_date', (product_id,))
        batches = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження препарату: {error}', 'danger')
        return redirect(url_for('products_list'))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not product:
        scoped_flash('Препарат не знайдено.', 'danger')
        return redirect(url_for('products_list'))

    return render_template('product_view.html', product=product, batches=batches)


@app.route('/products/delete/<int:product_id>', methods=['POST'])
@login_required
def products_delete(product_id):
    if session.get('role') != 'admin':
        scoped_flash('Недостатньо прав для видалення препарату.', 'danger')
        return redirect(url_for('products_list'))

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('DELETE FROM products WHERE id = %s', (product_id,))
        connection.commit()
        scoped_flash('Препарат видалено.', 'success')
    except Error as error:
        scoped_flash(f'Помилка видалення препарату: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(url_for('products_list'))


@app.route('/batches/create/<int:product_id>', methods=['GET', 'POST'])
@login_required
def batches_create(product_id):
    product = None
    warehouses = []
    suppliers = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT * FROM products WHERE id = %s LIMIT 1', (product_id,))
        product = cursor.fetchone()
        cursor.execute('SELECT id, name FROM warehouses WHERE is_active=1 ORDER BY name')
        warehouses = cursor.fetchall()
        cursor.execute('SELECT id, name FROM companies ORDER BY name')
        suppliers = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка: {error}', 'danger')
        return redirect(url_for('products_list'))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not product:
        scoped_flash('Препарат не знайдено.', 'danger')
        return redirect(url_for('products_list'))

    if request.method == 'POST':
        lot_number = request.form.get('lot_number', '').strip()
        manufacture_date = request.form.get('manufacture_date') or None
        expiry_date = request.form.get('expiry_date') or None
        supplier_id = request.form.get('supplier_id') or None
        warehouse_id = request.form.get('warehouse_id') or None
        qty = request.form.get('quantity') or '0'
        notes = request.form.get('notes') or None

        try:
            qty_val = float(qty)
        except (TypeError, ValueError):
            qty_val = 0

        if not lot_number or qty_val <= 0:
            scoped_flash('Будь ласка, вкажіть серію та позитивну кількість.', 'warning')
            return render_template('batch_form.html', product=product, warehouses=warehouses, suppliers=suppliers)

        if manufacture_date and expiry_date and not validate_date_range(manufacture_date, expiry_date):
            scoped_flash('Дата виробництва не може бути пізнішою за термін придатності.', 'warning')
            return render_template('batch_form.html', product=product, warehouses=warehouses, suppliers=suppliers)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                'INSERT INTO batches (product_id, lot_number, manufacture_date, expiry_date, supplier_id, quantity_received, quantity_remaining, warehouse_id, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)',
                (product_id, lot_number, manufacture_date or None, expiry_date or None, supplier_id or None, qty_val, qty_val, warehouse_id or None, notes),
            )
            batch_id = cursor.lastrowid

            # update stock_levels
            if warehouse_id:
                cursor.execute('SELECT id, quantity FROM stock_levels WHERE batch_id=%s AND warehouse_id=%s LIMIT 1', (batch_id, warehouse_id))
                row = cursor.fetchone()
                if row:
                    cursor.execute('UPDATE stock_levels SET quantity = quantity + %s WHERE id = %s', (qty_val, row[0]))
                else:
                    cursor.execute('INSERT INTO stock_levels (batch_id, warehouse_id, quantity, reserved_quantity) VALUES (%s,%s,%s,0)', (batch_id, warehouse_id, qty_val))

            # inventory movement record
            cursor.execute(
                "INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, to_warehouse_id, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s)",
                ('receipt', product_id, batch_id, qty_val, warehouse_id or None, session.get('user_id'), notes),
            )

            connection.commit()
            scoped_flash('Партію додано та запас оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('products_view', product_id=product_id)))
        except Error as error:
            scoped_flash(f'Помилка додавання партії: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('batch_form.html', product=product, warehouses=warehouses, suppliers=suppliers)


@app.route('/batches/list/<int:product_id>')
@login_required
def batches_list(product_id):
    batches = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT b.*, w.name AS warehouse_name, c.name AS supplier_name FROM batches b LEFT JOIN warehouses w ON b.warehouse_id=w.id LEFT JOIN companies c ON b.supplier_id=c.id WHERE b.product_id=%s ORDER BY b.expiry_date', (product_id,))
        batches = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження партій: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('batches_list.html', batches=batches)


def get_batches_expiring_within(days):
    results = []
    try:
        cutoff = (date.today() + timedelta(days=days)).isoformat()
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            'SELECT b.id, b.product_id, p.name AS product_name, b.lot_number, b.expiry_date, b.quantity_remaining, w.name AS warehouse_name FROM batches b JOIN products p ON p.id=b.product_id LEFT JOIN warehouses w ON w.id=b.warehouse_id WHERE b.expiry_date IS NOT NULL AND b.expiry_date <= %s ORDER BY b.expiry_date',
            (cutoff,)
        )
        results = cursor.fetchall()
    except Error:
        results = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return results


def get_expired_batches():
    results = []
    try:
        today = date.today().isoformat()
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            'SELECT b.id, b.product_id, p.name AS product_name, b.lot_number, b.expiry_date, b.quantity_remaining, w.name AS warehouse_name FROM batches b JOIN products p ON p.id=b.product_id LEFT JOIN warehouses w ON w.id=b.warehouse_id WHERE b.expiry_date IS NOT NULL AND b.expiry_date < %s ORDER BY b.expiry_date',
            (today,)
        )
        results = cursor.fetchall()
    except Error:
        results = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return results


def check_expiry_and_log():
    """Background job: check batches expiring within configured windows and log alerts."""
    try:
        # Ensure alert tables exist
        ensure_alert_tables_exist()

        # Load settings from DB (fallback to defaults)
        settings = get_alert_settings()
        w1 = int(settings.get('window1', 90))
        w2 = int(settings.get('window2', 60))
        w3 = int(settings.get('window3', 30))
        email_enabled = bool(int(settings.get('email_enabled', 0)))
        slack_enabled = bool(int(settings.get('slack_enabled', 0)))
        email_to = settings.get('email_to') or os.getenv('ALERT_EMAIL_TO')
        slack_webhook = settings.get('slack_webhook') or os.getenv('SLACK_WEBHOOK_URL')

        now = datetime.now().isoformat()
        buckets = [
            ('expiring_'+str(w1), get_batches_expiring_within(w1), w1),
            ('expiring_'+str(w2), get_batches_expiring_within(w2), w2),
            ('expiring_'+str(w3), get_batches_expiring_within(w3), w3),
            ('expired', get_expired_batches(), 0),
        ]

        for name, rows, window in buckets:
            if not rows:
                continue
            # build summary
            title = f"Pharma alert: {name} ({len(rows)} items)"
            sample_lines = []
            for r in rows[:20]:
                sample_lines.append(f"{r.get('product_name')} lot:{r.get('lot_number')} exp:{r.get('expiry_date')} qty:{r.get('quantity_remaining')} at {r.get('warehouse_name')}")
            body = f"Expiry check at {now}\nBucket: {name} (window={window})\nTotal: {len(rows)}\n\n" + "\n".join(sample_lines)

            # Persist alert
            try:
                save_alert_to_db(title, body, len(rows))
            except Exception:
                pass

            # Send notifications
            if email_enabled and email_to:
                try:
                    send_email(title, body, email_to)
                except Exception:
                    pass
            if slack_enabled and slack_webhook:
                try:
                    send_slack(title + "\n" + ("\n".join(sample_lines[:5])), slack_webhook)
                except Exception:
                    pass
    except Exception as e:
        try:
            import logging
            logging.getLogger(__name__).exception('Error while running expiry check: %s', e)
        except Exception:
            pass


def ensure_alert_tables_exist():
    cursor = None
    connection = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_alerts (
                id INT AUTO_INCREMENT PRIMARY KEY,
                title VARCHAR(255),
                body TEXT,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                read_flag TINYINT DEFAULT 0,
                item_count INT DEFAULT 0
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        ''')
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_alert_settings (
                id INT PRIMARY KEY,
                window1 INT DEFAULT 90,
                window2 INT DEFAULT 60,
                window3 INT DEFAULT 30,
                email_enabled TINYINT DEFAULT 0,
                slack_enabled TINYINT DEFAULT 0,
                email_to TEXT,
                slack_webhook TEXT
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        ''')

        smtp_columns = [
            ('smtp_host', 'VARCHAR(255) DEFAULT NULL'),
            ('smtp_port', 'INT DEFAULT 25'),
            ('smtp_username', 'VARCHAR(255) DEFAULT NULL'),
            ('smtp_password', 'TEXT DEFAULT NULL'),
            ('smtp_encryption', "VARCHAR(16) DEFAULT 'none'"),
            ('smtp_from', 'VARCHAR(255) DEFAULT NULL'),
        ]
        for column_name, definition in smtp_columns:
            cursor.execute('SHOW COLUMNS FROM pharma_alert_settings LIKE %s', (column_name,))
            if cursor.fetchone() is None:
                cursor.execute(f'ALTER TABLE pharma_alert_settings ADD COLUMN {column_name} {definition}')

        cursor.execute('SELECT COUNT(*) FROM pharma_alert_settings')
        cnt = cursor.fetchone()[0]
        if cnt == 0:
            cursor.execute('INSERT INTO pharma_alert_settings (id) VALUES (1)')
        connection.commit()
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def get_alert_settings():
    settings = {}
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT * FROM pharma_alert_settings WHERE id = 1 LIMIT 1')
        row = cursor.fetchone()
        if row:
            settings = {k: (v if v is not None else '') for k, v in row.items()}
    except Exception:
        settings = {}
    finally:
        try:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        except Exception:
            pass
    return settings


def save_alert_to_db(title, body, item_count=0):
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('INSERT INTO pharma_alerts (title, body, item_count) VALUES (%s,%s,%s)', (title, body, item_count))
        connection.commit()
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def ensure_index_exists(connection, table_name, index_name, columns):
    cursor = None
    try:
        cursor = connection.cursor()
        cursor.execute('SHOW INDEX FROM `%s` WHERE Key_name = %%s' % table_name, (index_name,))
        if cursor.fetchone() is None:
            cursor.execute(f'CREATE INDEX `{index_name}` ON `{table_name}` ({columns})')
            connection.commit()
    finally:
        if cursor:
            cursor.close()


def ensure_pharma_documents_tables_exist():
    cursor = None
    connection = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor()

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_documents (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                order_id INT UNSIGNED,
                company_id INT UNSIGNED,
                doc_type VARCHAR(32) NOT NULL DEFAULT 'invoice',
                doc_number VARCHAR(64) NOT NULL UNIQUE,
                status VARCHAR(32) NOT NULL DEFAULT 'Draft',
                total_amount DECIMAL(18,2) NOT NULL DEFAULT 0,
                currency VARCHAR(8) DEFAULT 'UAH',
                due_date DATE,
                notes TEXT,
                created_by INT UNSIGNED,
                created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                INDEX idx_documents_company (company_id),
                INDEX idx_documents_status (status)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_document_items (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                document_id INT UNSIGNED NOT NULL,
                product_id INT UNSIGNED NULL,
                quantity DECIMAL(18,3) NOT NULL DEFAULT 0,
                unit_price DECIMAL(18,4) NOT NULL DEFAULT 0,
                line_total DECIMAL(18,2) NOT NULL DEFAULT 0,
                notes TEXT,
                FOREIGN KEY (document_id) REFERENCES pharma_documents(id) ON DELETE CASCADE,
                FOREIGN KEY (product_id) REFERENCES products(id) ON DELETE SET NULL,
                INDEX idx_document_items_document (document_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_accounts_receivable (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                company_id INT UNSIGNED,
                document_id INT UNSIGNED,
                amount_due DECIMAL(18,2) NOT NULL DEFAULT 0,
                amount_paid DECIMAL(18,2) NOT NULL DEFAULT 0,
                balance DECIMAL(18,2) NOT NULL DEFAULT 0,
                due_date DATE,
                status ENUM('open','partial','paid','overdue','cancelled') NOT NULL DEFAULT 'open',
                notes TEXT,
                created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                FOREIGN KEY (company_id) REFERENCES companies(id) ON DELETE SET NULL,
                FOREIGN KEY (document_id) REFERENCES pharma_documents(id) ON DELETE CASCADE,
                INDEX idx_ar_company (company_id),
                INDEX idx_ar_document (document_id),
                INDEX idx_ar_status (status)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')

        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_ar_payments (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                ar_id INT UNSIGNED NOT NULL,
                payment_date TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                amount DECIMAL(18,2) NOT NULL,
                method VARCHAR(64),
                notes TEXT,
                created_by INT UNSIGNED,
                FOREIGN KEY (ar_id) REFERENCES pharma_accounts_receivable(id) ON DELETE CASCADE,
                FOREIGN KEY (created_by) REFERENCES users(id) ON DELETE SET NULL,
                INDEX idx_ar_payments_ar (ar_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')

        ensure_index_exists(connection, 'pharma_documents', 'idx_documents_created_at', 'created_at')
        connection.commit()
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def get_document_type_choices():
    return [
        ('invoice', 'Рахунок-фактура'),
        ('waybill', 'ТТН'),
        ('delivery_note', 'Видаткова накладна'),
        ('act', 'Акт'),
        ('return', 'Повернення'),
        ('contract', 'Договір'),
        ('addendum', 'Додаткова угода'),
        ('account', 'Рахунок'),
    ]


def get_document_type_label(doc_type):
    mapping = dict(get_document_type_choices())
    return mapping.get(doc_type, doc_type or 'invoice')


def ensure_pricing_tables_exist():
    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS price_lists (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                name VARCHAR(255) NOT NULL,
                type VARCHAR(64),
                valid_from DATE,
                valid_to DATE,
                created_by INT UNSIGNED,
                created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (created_by) REFERENCES users(id) ON DELETE SET NULL
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS price_list_items (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                price_list_id INT UNSIGNED NOT NULL,
                product_id INT UNSIGNED NOT NULL,
                price DECIMAL(20,4) NOT NULL,
                currency VARCHAR(8) DEFAULT 'UAH',
                discount_percent DECIMAL(5,2) DEFAULT 0,
                created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (price_list_id) REFERENCES price_lists(id) ON DELETE CASCADE,
                UNIQUE KEY uq_price_list_product (price_list_id, product_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')
        connection.commit()
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def ensure_products_default_price_column_exists():
    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute("SHOW COLUMNS FROM products LIKE 'default_price'")
        if cursor.fetchone() is None:
            cursor.execute('ALTER TABLE products ADD COLUMN default_price DECIMAL(20,4) NOT NULL DEFAULT 0')
            connection.commit()
    except Error:
        pass
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def ensure_pharma_order_tables_exist():
    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_order_items (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                order_id INT UNSIGNED NOT NULL,
                product_id INT UNSIGNED NULL,
                quantity DECIMAL(18,3) NOT NULL DEFAULT 0,
                unit_price DECIMAL(18,4) NOT NULL DEFAULT 0,
                line_total DECIMAL(18,2) NOT NULL DEFAULT 0,
                notes TEXT,
                FOREIGN KEY (order_id) REFERENCES pharma_orders(id) ON DELETE CASCADE,
                FOREIGN KEY (product_id) REFERENCES products(id) ON DELETE SET NULL,
                INDEX idx_order_items_order (order_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pharma_order_status_history (
                id INT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
                order_id INT UNSIGNED NOT NULL,
                from_status VARCHAR(50),
                to_status VARCHAR(50),
                changed_by INT UNSIGNED,
                changed_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                notes TEXT,
                FOREIGN KEY (order_id) REFERENCES pharma_orders(id) ON DELETE CASCADE,
                FOREIGN KEY (changed_by) REFERENCES users(id) ON DELETE SET NULL,
                INDEX idx_order_status_history_order (order_id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        ''')
        connection.commit()
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def format_db_error_message(error):
    message = str(error)
    errno = getattr(error, 'errno', None)

    if errno == 1062:
        if 'price_list_items' in message or 'uq_price_list_product' in message:
            return 'Цей товар уже є в поточному прайсі. Оберіть інший товар або спочатку видаліть наявну позицію.'
        return 'Дані вже існують у базі. Перевірте, чи не дублюється запис.'

    if errno == 1146:
        if 'pharma_order_items' in message:
            return 'У базі відсутня таблиця для позицій замовлення. Спробуйте оновити структуру БД за допомогою create_table.sql або перезапустіть сервер після оновлення.'
        return 'У базі відсутня потрібна таблиця. Спробуйте оновити структуру БД.'

    if errno == 1452:
        return 'Обраний запис не знайдено в довіднику. Перевірте, чи є обраний товар або компанія в базі.'

    return message


def get_price_list(price_list_id):
    price_list = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT pl.*, u.username AS created_by_name FROM price_lists pl LEFT JOIN users u ON u.id = pl.created_by WHERE pl.id = %s LIMIT 1', (price_list_id,))
        price_list = cursor.fetchone()
    except Error:
        price_list = None
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return price_list


def get_price_list_items(price_list_id):
    items = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('''
            SELECT pli.id, pli.price_list_id, pli.product_id, pli.price, pli.currency, pli.discount_percent,
                   p.name AS product_name, p.barcode
            FROM price_list_items pli
            LEFT JOIN products p ON p.id = pli.product_id
            WHERE pli.price_list_id = %s
            ORDER BY p.name
        ''', (price_list_id,))
        items = cursor.fetchall()
    except Error:
        items = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return items


def get_all_products_map():
    products = {}
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT id, name, barcode FROM products ORDER BY name')
        for product in cursor.fetchall():
            product_name = (product.get('name') or '').strip().lower()
            products[product['id']] = product
            if product_name:
                products[product_name] = product
            if product.get('barcode'):
                products[str(product['barcode'])] = product
    except Error:
        products = {}
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return products


def export_price_list_workbook(price_list, items):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = 'Price list'
    worksheet.append(['product_id', 'product_name', 'barcode', 'price', 'currency', 'discount_percent'])
    for item in items:
        worksheet.append([
            item.get('product_id'),
            item.get('product_name') or '',
            item.get('barcode') or '',
            item.get('price'),
            item.get('currency') or 'UAH',
            item.get('discount_percent') or 0,
        ])

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    filename = f"{(price_list.get('name') or 'price-list').replace(' ', '_').replace('/', '_')}.xlsx"
    return output, filename


def parse_price_import_rows(file_storage):
    workbook = load_workbook(getattr(file_storage, 'stream', file_storage), data_only=True)
    worksheet = workbook.active
    headers = []
    for cell in worksheet[1]:
        headers.append(str(cell.value or '').strip().lower())

    index_map = {}
    for idx, header in enumerate(headers, start=1):
        index_map[header] = idx

    required_headers = {'product_name', 'price'}
    if not required_headers.issubset(set(headers)):
        raise ValueError('Файл повинен містити колонки product_name та price')

    rows = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        if not row or all(value is None or str(value).strip() == '' for value in row):
            continue

        product_name = row[index_map.get('product_name', 0) - 1] if 'product_name' in index_map else None
        product_id = row[index_map.get('product_id', 0) - 1] if 'product_id' in index_map else None
        barcode = row[index_map.get('barcode', 0) - 1] if 'barcode' in index_map else None
        price = row[index_map.get('price', 0) - 1] if 'price' in index_map else None
        currency = row[index_map.get('currency', 0) - 1] if 'currency' in index_map else 'UAH'
        discount = row[index_map.get('discount_percent', 0) - 1] if 'discount_percent' in index_map else 0

        rows.append({
            'product_id': product_id,
            'product_name': product_name,
            'barcode': barcode,
            'price': price,
            'currency': currency,
            'discount_percent': discount,
        })

    return rows


def get_smtp_settings():
    settings = get_alert_settings()
    host = (settings.get('smtp_host') or os.getenv('SMTP_HOST') or '').strip()
    port = int(settings.get('smtp_port') or os.getenv('SMTP_PORT', 25) or 25)
    username = (settings.get('smtp_username') or os.getenv('SMTP_USER') or '').strip()
    password = (settings.get('smtp_password') or os.getenv('SMTP_PASSWORD') or '').strip()
    encryption = (settings.get('smtp_encryption') or os.getenv('SMTP_ENCRYPTION', 'none') or 'none').strip().lower()
    if encryption not in {'ssl', 'tls', 'none'}:
        encryption = 'none'
    from_addr = (settings.get('smtp_from') or os.getenv('SMTP_FROM') or username or f'noreply@{host}').strip()
    return {
        'host': host,
        'port': port,
        'username': username,
        'password': password,
        'encryption': encryption,
        'from': from_addr,
    }


def build_document_export_workbook(document, items):
    company_settings = get_company_settings() or {}
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = 'Документ'
    worksheet.append(['Тип документа', document.get('doc_type') or 'invoice'])
    worksheet.append(['Номер документа', document.get('doc_number') or ''])
    worksheet.append(['Компанія', document.get('company_name') or ''])
    worksheet.append(['Наша компанія', company_settings.get('name') or ''])
    worksheet.append(['Юридична адреса', company_settings.get('reg_address') or ''])
    worksheet.append(['Фактична адреса', company_settings.get('actual_address') or ''])
    worksheet.append(['IBAN', company_settings.get('iban') or ''])
    worksheet.append(['Банк', company_settings.get('bank_name') or ''])
    worksheet.append(['МФО', company_settings.get('bank_mfo') or ''])
    worksheet.append(['Статус', document.get('status') or ''])
    worksheet.append(['Сума', document.get('total_amount') or 0])
    worksheet.append(['Валюта', document.get('currency') or 'UAH'])
    worksheet.append(['Термін оплати', document.get('due_date') or ''])
    worksheet.append(['Товар', 'Кількість', 'Ціна', 'Разом', 'Нотатка'])

    for item in items:
        worksheet.append([
            item.get('product_name') or item.get('product_id') or '',
            item.get('quantity') or 0,
            item.get('unit_price') or 0,
            item.get('line_total') or 0,
            item.get('notes') or '',
        ])

    worksheet.append(['Нотатки', document.get('notes') or ''])
    worksheet.append([])
    worksheet.append(['Загальна сума', document.get('total_amount') or 0, document.get('currency') or 'UAH'])
    return workbook


def send_email(subject, body, to_addrs, attachments=None, smtp_config=None):
    effective_config = smtp_config or get_smtp_settings()
    host = effective_config.get('host')
    port = int(effective_config.get('port') or 25)
    username = effective_config.get('username') or ''
    password = effective_config.get('password') or ''
    if not host or not to_addrs:
        return False, 'SMTP host or recipient missing'

    server = None
    try:
        msg = EmailMessage()
        msg['Subject'] = subject
        msg['From'] = effective_config.get('from') or (username or f'noreply@{host}')
        msg['To'] = to_addrs
        msg.set_content(body)

        for filename, mimetype, payload in attachments or []:
            maintype, subtype = mimetype.split('/', 1)
            msg.add_attachment(payload, maintype=maintype, subtype=subtype, filename=filename)

        encryption = effective_config.get('encryption') or 'none'
        if encryption == 'ssl':
            server = smtplib.SMTP_SSL(host, port, timeout=10)
        else:
            server = smtplib.SMTP(host, port, timeout=10)
            if encryption == 'tls':
                server.starttls()

        if username and password:
            server.login(username, password)

        server.send_message(msg)
        server.quit()
        server = None
        return True, None
    except Exception as exc:
        try:
            if server:
                server.quit()
        except Exception:
            pass
        return False, str(exc)


def send_slack(message, webhook_url=None):
    webhook = webhook_url or os.getenv('SLACK_WEBHOOK_URL')
    if not webhook:
        return
    payload = {'text': message}
    headers = {'Content-Type': 'application/json'}
    requests.post(webhook, data=json.dumps(payload), headers=headers, timeout=10)


def get_critical_stock(threshold=10):
    items = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            'SELECT p.id AS product_id, p.name AS product_name, COALESCE(SUM(sl.quantity - sl.reserved_quantity),0) AS available_qty FROM products p LEFT JOIN batches b ON b.product_id = p.id LEFT JOIN stock_levels sl ON sl.batch_id = b.id GROUP BY p.id HAVING available_qty <= %s ORDER BY available_qty ASC',
            (threshold,)
        )
        items = cursor.fetchall()
    except Error:
        items = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return items


@app.route('/pharma/dashboard')
@login_required
def pharma_dashboard():
    exp90 = get_batches_expiring_within(90)
    exp60 = get_batches_expiring_within(60)
    exp30 = get_batches_expiring_within(30)
    expired = get_expired_batches()
    critical = get_critical_stock(threshold=10)
    return render_template('pharma_dashboard.html', exp90=exp90, exp60=exp60, exp30=exp30, expired=expired, critical=critical)


@app.route('/pharma/alerts')
@login_required
@admin_required
def pharma_alerts():
    alerts = []
    try:
        ensure_alert_tables_exist()
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT id, title, body, created_at, read_flag, item_count FROM pharma_alerts ORDER BY created_at DESC LIMIT 200')
        alerts = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка при завантаженні оповіщень: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return render_template('expiry_alerts.html', alerts=alerts)


@app.route('/pharma/alerts/json')
@login_required
@admin_required
def pharma_alerts_json():
    # Paginated JSON API for alerts (admin only)
    try:
        page = int(request.args.get('page', 1))
    except (TypeError, ValueError):
        page = 1
    try:
        page_size = int(request.args.get('page_size', 50))
    except (TypeError, ValueError):
        page_size = 50
    if page_size <= 0:
        page_size = 50
    offset = (max(1, page) - 1) * page_size

    result = {'alerts': [], 'page': page, 'page_size': page_size, 'total': 0}
    try:
        ensure_alert_tables_exist()
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT COUNT(*) AS cnt FROM pharma_alerts')
        total_row = cursor.fetchone()
        total = int(total_row['cnt'] if isinstance(total_row, dict) and 'cnt' in total_row else (total_row[0] if total_row else 0))
        result['total'] = total

        cursor.execute('SELECT id, title, body, created_at, read_flag, item_count FROM pharma_alerts ORDER BY created_at DESC LIMIT %s OFFSET %s', (page_size, offset))
        rows = cursor.fetchall() or []
        safe_rows = []
        for row in rows:
            safe_rows.append({
                'id': row.get('id'),
                'title': row.get('title'),
                'body': row.get('body'),
                'created_at': row.get('created_at').isoformat() if hasattr(row.get('created_at'), 'isoformat') else row.get('created_at'),
                'read_flag': bool(row.get('read_flag')),
                'item_count': int(row.get('item_count') or 0),
            })
        result['alerts'] = safe_rows
    except Exception as e:
        return jsonify(success=False, error=str(e)), 500
    finally:
        try:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        except Exception:
            pass
    return jsonify(success=True, **result)


@app.route('/pharma/alerts/mark-read/<int:alert_id>', methods=['POST'])
@login_required
@admin_required
def pharma_alert_mark_read(alert_id):
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('UPDATE pharma_alerts SET read_flag = 1 WHERE id = %s', (alert_id,))
        connection.commit()
        scoped_flash('Оповіщення позначено як прочитане.', 'success')
    except Error as error:
        scoped_flash(f'Помилка при оновленні оповіщення: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return redirect(url_for('pharma_alerts'))


@app.route('/pharma/alerts/mark-all-read', methods=['POST'])
@login_required
@admin_required
def pharma_alert_mark_all_read():
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('UPDATE pharma_alerts SET read_flag = 1 WHERE read_flag = 0')
        connection.commit()
        scoped_flash('Усі оповіщення позначено як прочитані.', 'success')
    except Error as error:
        scoped_flash(f'Помилка при оновленні оповіщень: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return redirect(url_for('pharma_alerts'))


@app.route('/pharma/alerts/mark-read-json', methods=['POST'])
@login_required
@admin_required
def pharma_alert_mark_read_json():
    error_response = validate_ajax_csrf()
    if error_response:
        return error_response
    data = request.get_json(silent=True) or {}
    alert_id = data.get('alert_id')
    if not alert_id:
        return jsonify(success=False, error='alert_id missing'), 400
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('UPDATE pharma_alerts SET read_flag = 1 WHERE id = %s', (int(alert_id),))
        connection.commit()
    except Exception as e:
        return jsonify(success=False, error=str(e)), 500
    finally:
        try:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        except Exception:
            pass
    return jsonify(success=True)


@app.route('/pharma/alerts/mark-all-read-json', methods=['POST'])
@login_required
@admin_required
def pharma_alert_mark_all_read_json():
    error_response = validate_ajax_csrf()
    if error_response:
        return error_response
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('UPDATE pharma_alerts SET read_flag = 1 WHERE read_flag = 0')
        connection.commit()
    except Exception as e:
        return jsonify(success=False, error=str(e)), 500
    finally:
        try:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        except Exception:
            pass
    return jsonify(success=True)


@app.route('/pharma/alerts/settings', methods=['GET', 'POST'])
@login_required
@admin_required
def pharma_alert_settings():
    message = None
    current_settings = get_alert_settings()
    if request.method == 'POST':
        w1 = int(request.form.get('window1') or 90)
        w2 = int(request.form.get('window2') or 60)
        w3 = int(request.form.get('window3') or 30)
        email_to = request.form.get('email_to') or ''
        email_enabled = 1 if request.form.get('email_enabled') == '1' else 0
        slack_webhook = request.form.get('slack_webhook') or ''
        slack_enabled = 1 if request.form.get('slack_enabled') == '1' else 0
        smtp_host = request.form.get('smtp_host') or current_settings.get('smtp_host') or ''
        smtp_port = int(request.form.get('smtp_port') or current_settings.get('smtp_port') or 25)
        smtp_username = request.form.get('smtp_username') or current_settings.get('smtp_username') or ''
        smtp_password = request.form.get('smtp_password') or current_settings.get('smtp_password') or ''
        smtp_encryption = request.form.get('smtp_encryption') or current_settings.get('smtp_encryption') or 'none'
        smtp_from = request.form.get('smtp_from') or current_settings.get('smtp_from') or ''

        if smtp_encryption not in {'none', 'tls', 'ssl'}:
            smtp_encryption = 'none'

        try:
            ensure_alert_tables_exist()
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                'UPDATE pharma_alert_settings SET window1=%s, window2=%s, window3=%s, email_enabled=%s, slack_enabled=%s, email_to=%s, slack_webhook=%s, smtp_host=%s, smtp_port=%s, smtp_username=%s, smtp_password=%s, smtp_encryption=%s, smtp_from=%s WHERE id=1',
                (w1, w2, w3, email_enabled, slack_enabled, email_to, slack_webhook, smtp_host or None, smtp_port, smtp_username or None, smtp_password or None, smtp_encryption, smtp_from or None),
            )
            connection.commit()
            message = 'Налаштування оновлено.'
        except Error as error:
            scoped_flash(f'Помилка збереження налаштувань: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    settings = get_alert_settings()
    return render_template('expiry_settings.html', settings=settings, message=message)


@app.route('/pharma/documents')
@login_required
def pharma_documents():
    ensure_pharma_documents_tables_exist()
    documents = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT d.id, d.doc_type, d.doc_number, d.status, d.total_amount, d.currency, d.due_date, d.created_at,
                   c.name AS company_name
            FROM pharma_documents d
            LEFT JOIN companies c ON c.id = d.company_id
            ORDER BY d.created_at DESC
            '''
        )
        documents = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження документів: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('pharma_documents.html', documents=documents)


@app.route('/pharma/documents/new', methods=['GET', 'POST'])
@login_required
def pharma_documents_new():
    ensure_pharma_documents_tables_exist()
    companies = []
    products = []
    orders = []

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT id, name FROM companies ORDER BY name')
        companies = cursor.fetchall()
        cursor.execute('SELECT id, name FROM products ORDER BY name')
        products = cursor.fetchall()
        cursor.execute('SELECT id, order_number FROM pharma_orders ORDER BY created_at DESC LIMIT 200')
        orders = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження довідників: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if request.method == 'POST':
        doc_type = request.form.get('doc_type') or 'invoice'
        doc_number = request.form.get('doc_number', '').strip()
        company_id = request.form.get('company_id') or None
        order_id = request.form.get('order_id') or None
        status = request.form.get('status') or 'Draft'
        due_date = request.form.get('due_date') or None
        currency = request.form.get('currency') or 'UAH'
        notes = request.form.get('notes') or None

        if not doc_number:
            scoped_flash('Будь ласка, вкажіть номер документа.', 'warning')
            return render_template('pharma_document_form.html', companies=companies, products=products, orders=orders, form_type='new')

        line_items = []
        total_amount = 0.0
        for idx in range(1, 6):
            product_id = request.form.get(f'product_{idx}')
            qty_raw = request.form.get(f'quantity_{idx}')
            price_raw = request.form.get(f'price_{idx}')
            note_raw = request.form.get(f'item_note_{idx}') or None
            if not product_id:
                continue
            try:
                qty = float(qty_raw or 0)
                price = float(price_raw or 0)
            except (TypeError, ValueError):
                scoped_flash('Невірний формат кількості або ціни.', 'warning')
                return render_template('pharma_document_form.html', companies=companies, products=products, orders=orders, form_type='new')

            if qty <= 0:
                continue

            line_total = round(qty * price, 2)
            total_amount += line_total
            line_items.append((int(product_id), qty, price, line_total, note_raw))

        if not line_items:
            scoped_flash('Додайте щонайменше один товар у документ.', 'warning')
            return render_template('pharma_document_form.html', companies=companies, products=products, orders=orders, form_type='new')

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                '''
                INSERT INTO pharma_documents (order_id, company_id, doc_type, doc_number, status, total_amount, currency, due_date, notes, created_by)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                ''',
                (order_id or None, company_id or None, doc_type, doc_number, status, round(total_amount, 2), currency, due_date or None, notes, session.get('user_id')),
            )
            document_id = cursor.lastrowid

            for product_id, qty, price, line_total, note_raw in line_items:
                cursor.execute(
                    'INSERT INTO pharma_document_items (document_id, product_id, quantity, unit_price, line_total, notes) VALUES (%s,%s,%s,%s,%s,%s)',
                    (document_id, product_id, qty, price, line_total, note_raw),
                )

            if company_id and round(total_amount, 2) > 0:
                cursor.execute(
                    'INSERT INTO pharma_accounts_receivable (company_id, document_id, amount_due, amount_paid, balance, due_date, status, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)',
                    (company_id, document_id, round(total_amount, 2), 0 if status != 'Paid' else round(total_amount, 2), round(total_amount, 2) if status != 'Paid' else 0, due_date or None, 'open' if status != 'Paid' else 'paid', notes),
                )

            connection.commit()
            scoped_flash('Документ успішно створено.', 'success')
            return redirect(get_post_save_redirect(url_for('pharma_document_view', document_id=document_id)))
        except Error as error:
            scoped_flash(f'Помилка створення документа: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('pharma_document_form.html', companies=companies, products=products, orders=orders, form_type='new')


@app.route('/pharma/documents/view/<int:document_id>')
@login_required
def pharma_document_view(document_id):
    ensure_pharma_documents_tables_exist()
    document = None
    items = []
    company_settings = get_company_settings() or {}
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT d.*, c.name AS company_name, c.contact_email AS company_email, o.order_number,
                   u.username AS created_by_name
            FROM pharma_documents d
            LEFT JOIN companies c ON c.id = d.company_id
            LEFT JOIN pharma_orders o ON o.id = d.order_id
            LEFT JOIN users u ON u.id = d.created_by
            WHERE d.id = %s
            LIMIT 1
            ''',
            (document_id,),
        )
        document = cursor.fetchone()

        cursor.execute(
            '''
            SELECT di.*, p.name AS product_name
            FROM pharma_document_items di
            LEFT JOIN products p ON p.id = di.product_id
            WHERE di.document_id = %s
            ORDER BY di.id
            ''',
            (document_id,),
        )
        items = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження документа: {error}', 'danger')
        return redirect(url_for('pharma_documents'))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not document:
        scoped_flash('Документ не знайдено.', 'danger')
        return redirect(url_for('pharma_documents'))

    return render_template('pharma_document_view.html', document=document, items=items, company_settings=company_settings)


@app.route('/pharma/documents/<int:document_id>/export.xlsx')
@login_required
def pharma_document_export_excel(document_id):
    ensure_pharma_documents_tables_exist()
    document = None
    items = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT d.*, c.name AS company_name
            FROM pharma_documents d
            LEFT JOIN companies c ON c.id = d.company_id
            WHERE d.id = %s
            LIMIT 1
            ''',
            (document_id,),
        )
        document = cursor.fetchone()

        cursor.execute(
            '''
            SELECT di.*, p.name AS product_name
            FROM pharma_document_items di
            LEFT JOIN products p ON p.id = di.product_id
            WHERE di.document_id = %s
            ORDER BY di.id
            ''',
            (document_id,),
        )
        items = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка формування Excel: {error}', 'danger')
        return redirect(url_for('pharma_documents'))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not document:
        scoped_flash('Документ не знайдено.', 'danger')
        return redirect(url_for('pharma_documents'))

    workbook = build_document_export_workbook(document, items)
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    filename = f"{(document.get('doc_type') or 'document').replace(' ', '_')}_{(document.get('doc_number') or 'document').replace(' ', '_')}.xlsx"
    return send_file(output, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name=filename)


@app.route('/pharma/documents/<int:document_id>/send-email', methods=['POST'])
@login_required
def pharma_document_send_email(document_id):
    ensure_pharma_documents_tables_exist()
    document = None
    items = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT d.*, c.name AS company_name, c.contact_email AS company_email
            FROM pharma_documents d
            LEFT JOIN companies c ON c.id = d.company_id
            WHERE d.id = %s
            LIMIT 1
            ''',
            (document_id,),
        )
        document = cursor.fetchone()

        cursor.execute(
            '''
            SELECT di.*, p.name AS product_name
            FROM pharma_document_items di
            LEFT JOIN products p ON p.id = di.product_id
            WHERE di.document_id = %s
            ORDER BY di.id
            ''',
            (document_id,),
        )
        items = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка підготовки листа: {error}', 'danger')
        return redirect(url_for('pharma_document_view', document_id=document_id))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not document:
        scoped_flash('Документ не знайдено.', 'danger')
        return redirect(url_for('pharma_documents'))

    email_to = request.form.get('email_to', '').strip() or (document.get('company_email') or '').strip()
    if not email_to:
        scoped_flash('Вкажіть адресу отримувача.', 'warning')
        return redirect(url_for('pharma_document_view', document_id=document_id))

    workbook = build_document_export_workbook(document, items)
    excel_output = BytesIO()
    workbook.save(excel_output)
    excel_output.seek(0)
    attachment_name = f"{(document.get('doc_type') or 'document').replace(' ', '_')}_{(document.get('doc_number') or 'document').replace(' ', '_')}.xlsx"

    total_amount = document.get('total_amount') or 0
    currency = document.get('currency') or 'UAH'
    body = (
        "Шановні,\n\n"
        f"Надсилаємо {document.get('doc_type') or 'документ'} {document.get('doc_number') or ''} "
        f"для компанії {document.get('company_name') or '—'}.\n"
        f"Сума: {total_amount} {currency}.\n\n"
        "Додаток: Excel-файл з деталями документа."
    )

    success, error = send_email(
        subject=f"{document.get('doc_type') or 'Документ'} {document.get('doc_number') or ''}",
        body=body,
        to_addrs=email_to,
        attachments=[(attachment_name, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', excel_output.getvalue())],
    )

    if success:
        scoped_flash('Рахунок успішно відправлено на email.', 'success')
    else:
        scoped_flash(f'Не вдалося відправити email: {error}', 'danger')

    return redirect(url_for('pharma_document_view', document_id=document_id))


@app.route('/pharma/ar')
@login_required
def pharma_ar():
    ensure_pharma_documents_tables_exist()
    receivables = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT ar.id, ar.company_id, ar.document_id, ar.amount_due, ar.amount_paid, ar.balance,
                   ar.due_date, ar.status, c.name AS company_name, d.doc_number
            FROM pharma_accounts_receivable ar
            LEFT JOIN companies c ON c.id = ar.company_id
            LEFT JOIN pharma_documents d ON d.id = ar.document_id
            ORDER BY ar.due_date IS NULL, ar.due_date ASC, ar.created_at DESC
            '''
        )
        receivables = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження дебіторки: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('pharma_ar.html', receivables=receivables)


@app.route('/pharma/ar/view/<int:ar_id>')
@login_required
def pharma_ar_view(ar_id):
    ensure_pharma_documents_tables_exist()
    receivable = None
    payments = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT ar.*, c.name AS company_name, d.doc_number
            FROM pharma_accounts_receivable ar
            LEFT JOIN companies c ON c.id = ar.company_id
            LEFT JOIN pharma_documents d ON d.id = ar.document_id
            WHERE ar.id = %s
            LIMIT 1
            ''',
            (ar_id,),
        )
        receivable = cursor.fetchone()

        cursor.execute(
            '''
            SELECT p.id, p.payment_date, p.amount, p.method, p.notes, u.username AS created_by_name
            FROM pharma_ar_payments p
            LEFT JOIN users u ON u.id = p.created_by
            WHERE p.ar_id = %s
            ORDER BY p.payment_date DESC
            ''',
            (ar_id,),
        )
        payments = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження дебіторки: {error}', 'danger')
        return redirect(url_for('pharma_ar'))
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if not receivable:
        scoped_flash('Рахунок дебіторки не знайдено.', 'danger')
        return redirect(url_for('pharma_ar'))

    return render_template('pharma_ar_view.html', receivable=receivable, payments=payments)


@app.route('/pharma/ar/pay/<int:ar_id>', methods=['POST'])
@login_required
def pharma_ar_pay(ar_id):
    ensure_pharma_documents_tables_exist()
    amount_raw = request.form.get('amount', '').strip()
    method = request.form.get('method') or 'cash'
    notes = request.form.get('notes') or None

    try:
        payment_amount = float(amount_raw)
    except (TypeError, ValueError):
        scoped_flash('Невірна сума оплати.', 'warning')
        return redirect(url_for('pharma_ar_view', ar_id=ar_id))

    if payment_amount <= 0:
        scoped_flash('Сума оплати має бути більшою за нуль.', 'warning')
        return redirect(url_for('pharma_ar_view', ar_id=ar_id))

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT amount_due, amount_paid, balance, due_date FROM pharma_accounts_receivable WHERE id = %s LIMIT 1', (ar_id,))
        receivable = cursor.fetchone()
        if not receivable:
            scoped_flash('Рахунок дебіторки не знайдено.', 'danger')
            return redirect(url_for('pharma_ar'))

        current_balance = float(receivable['balance'] or 0)
        if payment_amount > current_balance:
            scoped_flash('Сума оплати перевищує поточний залишок.', 'warning')
            return redirect(url_for('pharma_ar_view', ar_id=ar_id))

        new_paid = float(receivable['amount_paid'] or 0) + payment_amount
        new_balance = round(current_balance - payment_amount, 2)
        if new_balance <= 0:
            status = 'paid'
        elif new_balance < float(receivable['amount_due'] or 0):
            status = 'partial'
        else:
            status = 'open'

        cursor.execute(
            'INSERT INTO pharma_ar_payments (ar_id, amount, method, notes, created_by) VALUES (%s,%s,%s,%s,%s)',
            (ar_id, payment_amount, method, notes, session.get('user_id')),
        )
        cursor.execute(
            'UPDATE pharma_accounts_receivable SET amount_paid = %s, balance = %s, status = %s, updated_at = CURRENT_TIMESTAMP WHERE id = %s',
            (round(new_paid, 2), round(new_balance, 2), status, ar_id),
        )
        connection.commit()
        scoped_flash('Оплату зафіксовано.', 'success')
    except Error as error:
        scoped_flash(f'Помилка збереження оплати: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(url_for('pharma_ar_view', ar_id=ar_id))


@app.route('/pricing')
@login_required
def pricing_list():
    ensure_pricing_tables_exist()
    price_lists = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('''
            SELECT pl.id, pl.name, pl.type, pl.valid_from, pl.valid_to, pl.created_at,
                   u.username AS created_by_name,
                   (SELECT COUNT(*) FROM price_list_items pli WHERE pli.price_list_id = pl.id) AS item_count
            FROM price_lists pl
            LEFT JOIN users u ON u.id = pl.created_by
            ORDER BY pl.created_at DESC
        ''')
        price_lists = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження прайсів: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('pricing_list.html', price_lists=price_lists)


@app.route('/pricing/create', methods=['GET', 'POST'])
@login_required
def pricing_create():
    ensure_pricing_tables_exist()
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        price_type = request.form.get('type', '').strip()
        valid_from = request.form.get('valid_from') or None
        valid_to = request.form.get('valid_to') or None

        if not name or not price_type:
            scoped_flash('Будь ласка, заповніть назву та тип прайсу.', 'warning')
            return render_template('pricing_form.html', price_list=None)

        if valid_from and valid_to and not validate_date_range(valid_from, valid_to):
            scoped_flash('Дата початку не може бути пізнішою за дату завершення.', 'warning')
            return render_template('pricing_form.html', price_list=None)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                'INSERT INTO price_lists (name, type, valid_from, valid_to, created_by) VALUES (%s,%s,%s,%s,%s)',
                (name, price_type, valid_from, valid_to, session.get('user_id')),
            )
            connection.commit()
            price_list_id = cursor.lastrowid
            scoped_flash('Прайс успішно створено.', 'success')
            return redirect(get_post_save_redirect(url_for('pricing_view', price_list_id=price_list_id)))
        except Error as error:
            scoped_flash(f'Помилка створення прайсу: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('pricing_form.html', price_list=None)


@app.route('/pricing/<int:price_list_id>/edit', methods=['GET', 'POST'])
@login_required
def pricing_edit(price_list_id):
    ensure_pricing_tables_exist()
    price_list = get_price_list(price_list_id)
    if not price_list:
        scoped_flash('Прайс не знайдено.', 'danger')
        return redirect(url_for('pricing_list'))

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        price_type = request.form.get('type', '').strip()
        valid_from = request.form.get('valid_from') or None
        valid_to = request.form.get('valid_to') or None

        if not name or not price_type:
            scoped_flash('Будь ласка, заповніть назву та тип прайсу.', 'warning')
            return render_template('pricing_form.html', price_list=price_list)

        if valid_from and valid_to and not validate_date_range(valid_from, valid_to):
            scoped_flash('Дата початку не може бути пізнішою за дату завершення.', 'warning')
            return render_template('pricing_form.html', price_list=price_list)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            cursor.execute(
                'UPDATE price_lists SET name=%s, type=%s, valid_from=%s, valid_to=%s WHERE id=%s',
                (name, price_type, valid_from, valid_to, price_list_id),
            )
            connection.commit()
            scoped_flash('Прайс оновлено.', 'success')
            return redirect(get_post_save_redirect(url_for('pricing_view', price_list_id=price_list_id)))
        except Error as error:
            scoped_flash(f'Помилка оновлення прайсу: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    return render_template('pricing_form.html', price_list=price_list)


@app.route('/pricing/<int:price_list_id>', methods=['GET', 'POST'])
@login_required
def pricing_view(price_list_id):
    ensure_pricing_tables_exist()
    price_list = get_price_list(price_list_id)
    if not price_list:
        scoped_flash('Прайс не знайдено.', 'danger')
        return redirect(url_for('pricing_list'))

    products = get_all_products_map()
    product_options = list({product['id']: product for product in products.values()}.values())
    items = get_price_list_items(price_list_id)

    if request.method == 'POST':
        action = request.form.get('action')
        item_id = request.form.get('item_id')
        product_id = request.form.get('product_id') or None
        price = request.form.get('price') or None
        currency = request.form.get('currency') or 'UAH'
        discount_percent = request.form.get('discount_percent') or 0

        try:
            price_value = float(price) if price is not None else None
            discount_value = float(discount_percent) if discount_percent is not None else 0
        except (TypeError, ValueError):
            scoped_flash('Невірний формат ціни або знижки.', 'warning')
            return render_template('pricing_view.html', price_list=price_list, items=items, products=product_options, selected_product=None)

        if action == 'delete_item' and item_id:
            try:
                connection = get_db_connection()
                cursor = connection.cursor()
                cursor.execute('DELETE FROM price_list_items WHERE id = %s AND price_list_id = %s', (item_id, price_list_id))
                connection.commit()
                scoped_flash('Позицію видалено.', 'success')
            except Error as error:
                scoped_flash(f'Помилка видалення позиції: {error}', 'danger')
            finally:
                if cursor:
                    cursor.close()
                if connection:
                    connection.close()
            return redirect(url_for('pricing_view', price_list_id=price_list_id))

        if not product_id or price_value is None:
            scoped_flash('Будь ласка, оберіть товар і вкажіть ціну.', 'warning')
            return render_template('pricing_view.html', price_list=price_list, items=items, products=product_options, selected_product=None)

        try:
            connection = get_db_connection()
            cursor = connection.cursor()
            if item_id:
                cursor.execute(
                    'UPDATE price_list_items SET product_id=%s, price=%s, currency=%s, discount_percent=%s WHERE id=%s AND price_list_id=%s',
                    (int(product_id), price_value, currency, discount_value, int(item_id), price_list_id),
                )
                scoped_flash('Позицію оновлено.', 'success')
            else:
                cursor.execute(
                    'INSERT INTO price_list_items (price_list_id, product_id, price, currency, discount_percent) VALUES (%s,%s,%s,%s,%s)',
                    (price_list_id, int(product_id), price_value, currency, discount_value),
                )
                scoped_flash('Позицію додано.', 'success')
            connection.commit()
        except Error as error:
            scoped_flash(f'Помилка збереження позиції: {format_db_error_message(error)}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

        return redirect(url_for('pricing_view', price_list_id=price_list_id))

    return render_template('pricing_view.html', price_list=price_list, items=items, products=product_options, selected_product=None)


@app.route('/pricing/<int:price_list_id>/export')
@login_required
def pricing_export(price_list_id):
    ensure_pricing_tables_exist()
    price_list = get_price_list(price_list_id)
    if not price_list:
        scoped_flash('Прайс не знайдено.', 'danger')
        return redirect(url_for('pricing_list'))

    items = get_price_list_items(price_list_id)
    workbook, filename = export_price_list_workbook(price_list, items)
    return send_file(
        workbook,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename,
    )


@app.route('/pricing/<int:price_list_id>/import', methods=['POST'])
@login_required
def pricing_import(price_list_id):
    ensure_pricing_tables_exist()
    price_list = get_price_list(price_list_id)
    if not price_list:
        scoped_flash('Прайс не знайдено.', 'danger')
        return redirect(url_for('pricing_list'))

    uploaded_file = request.files.get('excel_file')
    if not uploaded_file or uploaded_file.filename == '':
        scoped_flash('Будь ласка, оберіть Excel-файл.', 'warning')
        return redirect(url_for('pricing_view', price_list_id=price_list_id))

    connection = None
    cursor = None
    try:
        rows = parse_price_import_rows(uploaded_file)
        products = get_all_products_map()
        imported = 0
        skipped = 0

        connection = get_db_connection()
        cursor = connection.cursor()
        for row in rows:
            product_name = row.get('product_name')
            product_id = row.get('product_id')
            barcode = row.get('barcode')
            price = row.get('price')
            currency = row.get('currency') or 'UAH'
            discount = row.get('discount_percent') or 0

            try:
                price_value = float(price)
                discount_value = float(discount)
            except (TypeError, ValueError):
                skipped += 1
                continue

            selected_product = None
            if product_id:
                selected_product = products.get(int(product_id)) if str(product_id).isdigit() else None
            if not selected_product and product_name:
                selected_product = products.get(str(product_name).strip().lower())
            if not selected_product and barcode:
                selected_product = products.get(str(barcode))

            if not selected_product:
                skipped += 1
                continue

            cursor.execute(
                'INSERT INTO price_list_items (price_list_id, product_id, price, currency, discount_percent) VALUES (%s,%s,%s,%s,%s) ON DUPLICATE KEY UPDATE price=%s, currency=%s, discount_percent=%s',
                (price_list_id, selected_product['id'], price_value, currency, discount_value, price_value, currency, discount_value),
            )
            imported += 1

        connection.commit()
        scoped_flash(f'Імпорт завершено: {imported} оновлено, {skipped} пропущено.', 'success')
    except Exception as error:
        scoped_flash(f'Помилка імпорту Excel: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(url_for('pricing_view', price_list_id=price_list_id))


def calculate_available_quantity(stock_rows):
    total = 0
    for row in stock_rows or []:
        quantity = float(row.get('quantity') or 0)
        reserved = float(row.get('reserved_quantity') or 0)
        total += max(quantity - reserved, 0)
    return total


def build_order_transfer_plan(stock_rows, required_quantity, target_warehouse_id=None):
    available_rows = []
    warehouse_totals = {}
    for row in stock_rows or []:
        quantity = float(row.get('quantity') or 0)
        if quantity <= 0:
            continue

        warehouse_id = int(row.get('warehouse_id'))
        warehouse_totals[warehouse_id] = warehouse_totals.get(warehouse_id, 0) + quantity
        available_rows.append({
            'stock_id': row.get('stock_id'),
            'batch_id': row.get('batch_id'),
            'warehouse_id': warehouse_id,
            'quantity': quantity,
            'reserved_quantity': float(row.get('reserved_quantity') or 0),
            'expiry_date': row.get('expiry_date'),
        })

    total_available = sum(row['quantity'] for row in available_rows)
    if total_available < float(required_quantity):
        return None, None, 'Недостатньо товару на складах.'

    if not available_rows:
        return None, None, 'Недостатньо товару на складах.'

    if target_warehouse_id is None:
        target_warehouse_id = max(warehouse_totals.items(), key=lambda item: (item[1], -item[0]))[0]
    else:
        target_warehouse_id = int(target_warehouse_id)

    target_available = sum(row['quantity'] for row in available_rows if row['warehouse_id'] == target_warehouse_id)
    deficit = max(float(required_quantity) - target_available, 0)
    if deficit <= 0:
        return [], target_warehouse_id, None

    source_rows = [row for row in available_rows if row['warehouse_id'] != target_warehouse_id]
    source_rows.sort(key=lambda row: (row['expiry_date'] or '9999-12-31', row['warehouse_id']))

    actions = []
    remaining = deficit
    for row in source_rows:
        take = min(row['quantity'], remaining)
        if take <= 0:
            continue
        actions.append({
            'stock_id': row['stock_id'],
            'batch_id': row['batch_id'],
            'from_warehouse_id': row['warehouse_id'],
            'to_warehouse_id': target_warehouse_id,
            'quantity': round(take, 4),
            'reserved_quantity': round(row['reserved_quantity'], 4),
        })
        remaining -= take
        if remaining <= 0:
            break

    if remaining > 0:
        return None, None, 'Недостатньо товару на складах.'

    return actions, target_warehouse_id, None


def fetch_available_stock_rows(product_id, cursor=None):
    own_cursor = cursor is None
    connection = None
    if own_cursor:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

    try:
        cursor.execute(
            """
            SELECT sl.id AS stock_id, sl.warehouse_id, sl.quantity, sl.reserved_quantity, b.id AS batch_id, b.expiry_date
            FROM stock_levels sl
            JOIN batches b ON b.id = sl.batch_id
            WHERE b.product_id = %s
            ORDER BY IFNULL(b.expiry_date, '9999-12-31') ASC, sl.warehouse_id ASC
            """,
            (product_id,),
        )
        return cursor.fetchall()
    finally:
        if own_cursor and cursor:
            cursor.close()
        if own_cursor and connection:
            connection.close()


def normalize_inventory_history_sort(sort_by=None, sort_dir=None):
    allowed_sort_fields = {'performed_at', 'movement_type', 'product_name', 'quantity', 'warehouse'}
    sort_by = sort_by if sort_by in allowed_sort_fields else 'performed_at'
    sort_dir = sort_dir.lower() if isinstance(sort_dir, str) else 'desc'
    if sort_dir not in {'asc', 'desc'}:
        sort_dir = 'desc'
    return sort_by, sort_dir


def fetch_inventory_movement_history(movement_types, sort_by='performed_at', sort_dir='desc'):
    sort_by, sort_dir = normalize_inventory_history_sort(sort_by, sort_dir)
    sort_map = {
        'performed_at': 'im.performed_at',
        'movement_type': 'im.movement_type',
        'product_name': 'p.name',
        'quantity': 'im.quantity',
        'warehouse': 'COALESCE(st.name, sf.name, \'\')',
    }
    order_clause = sort_map.get(sort_by, 'im.performed_at')

    placeholders = ','.join(['%s'] * len(movement_types)) if movement_types else 'NULL'
    query = f"""
        SELECT
            im.id,
            im.movement_type,
            im.product_id,
            p.name AS product_name,
            im.batch_id,
            im.quantity,
            im.from_warehouse_id,
            sf.name AS from_warehouse_name,
            im.to_warehouse_id,
            st.name AS to_warehouse_name,
            im.related_document,
            im.notes,
            im.performed_at
        FROM inventory_movements im
        JOIN products p ON p.id = im.product_id
        LEFT JOIN warehouses sf ON sf.id = im.from_warehouse_id
        LEFT JOIN warehouses st ON st.id = im.to_warehouse_id
        WHERE im.movement_type IN ({placeholders})
        ORDER BY {order_clause} {sort_dir}
    """

    connection = None
    cursor = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        params = tuple(movement_types)
        cursor.execute(query, params)
        return cursor.fetchall()
    except Error:
        return []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def apply_order_transfer_plan(transfer_plan, product_id, order_id, cursor, user_id):
    if not transfer_plan:
        return

    for action in transfer_plan:
        reserved_quantity = float(action.get('reserved_quantity') or 0)
        cursor.execute(
            'UPDATE stock_levels SET quantity = quantity - %s, reserved_quantity = GREATEST(0, reserved_quantity - %s) WHERE id = %s',
            (action['quantity'], reserved_quantity, action['stock_id']),
        )
        cursor.execute(
            'SELECT id FROM stock_levels WHERE batch_id=%s AND warehouse_id=%s LIMIT 1',
            (action['batch_id'], action['to_warehouse_id']),
        )
        destination_row = cursor.fetchone()
        if destination_row:
            cursor.execute(
                'UPDATE stock_levels SET quantity = quantity + %s, reserved_quantity = reserved_quantity + %s WHERE id = %s',
                (action['quantity'], reserved_quantity, destination_row[0]),
            )
        else:
            cursor.execute(
                'INSERT INTO stock_levels (batch_id, warehouse_id, quantity, reserved_quantity) VALUES (%s,%s,%s,%s)',
                (action['batch_id'], action['to_warehouse_id'], action['quantity'], reserved_quantity),
            )

        cursor.execute(
            'INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, to_warehouse_id, related_document, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)',
            (
                'transfer',
                product_id,
                action['batch_id'],
                action['quantity'],
                action['from_warehouse_id'],
                action['to_warehouse_id'],
                f'ORDER-{order_id}',
                user_id,
                f'Автоматичне переміщення для замовлення {order_id}',
            ),
        )


def allocate_stock(product_id, quantity, warehouse_id=None):
    """Allocate stock using FEFO (earliest expiry first).

    Returns list of (stock_level_id, batch_id, qty_allocated) or empty list if not enough.
    """
    needed = float(quantity)
    allocations = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        q = (
            "SELECT sl.id AS stock_id, sl.quantity, sl.reserved_quantity, b.id AS batch_id, b.quantity_remaining, b.expiry_date "
            "FROM stock_levels sl "
            "JOIN batches b ON b.id = sl.batch_id "
            "WHERE b.product_id = %s "
        )
        params = [product_id]
        if warehouse_id:
            q += " AND sl.warehouse_id = %s"
            params.append(warehouse_id)
        q += " ORDER BY IFNULL(b.expiry_date, '9999-12-31') ASC"
        cursor.execute(q, tuple(params))
        rows = cursor.fetchall()

        for r in rows:
            available = float(r['quantity']) - float(r['reserved_quantity'] or 0)
            if available <= 0:
                continue
            take = min(available, needed)
            allocations.append((r['stock_id'], r['batch_id'], take))
            needed -= take
            if needed <= 0:
                break
    except Error:
        return []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if needed > 0:
        return []
    return allocations


def allocate_reserved_stock(product_id, quantity, warehouse_id=None):
    needed = float(quantity)
    allocations = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        q = (
            "SELECT sl.id AS stock_id, sl.quantity, sl.reserved_quantity, b.id AS batch_id, b.quantity_remaining, b.expiry_date "
            "FROM stock_levels sl "
            "JOIN batches b ON b.id = sl.batch_id "
            "WHERE b.product_id = %s AND sl.reserved_quantity > 0 "
        )
        params = [product_id]
        if warehouse_id:
            q += " AND sl.warehouse_id = %s"
            params.append(warehouse_id)
        q += " ORDER BY IFNULL(b.expiry_date, '9999-12-31') ASC"
        cursor.execute(q, tuple(params))
        rows = cursor.fetchall()

        for r in rows:
            available_reserved = float(r['reserved_quantity'] or 0)
            if available_reserved <= 0:
                continue
            take = min(available_reserved, needed)
            allocations.append((r['stock_id'], r['batch_id'], take))
            needed -= take
            if needed <= 0:
                break
    except Error:
        return []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    if needed > 0:
        return []
    return allocations


@app.route('/inventory/stock')
@login_required
def inventory_stock():
    items = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            'SELECT sl.id, p.id AS product_id, p.name AS product_name, b.lot_number, sl.warehouse_id, w.name AS warehouse_name, sl.quantity, sl.reserved_quantity, b.expiry_date FROM stock_levels sl JOIN batches b ON b.id=sl.batch_id JOIN products p ON p.id=b.product_id LEFT JOIN warehouses w ON w.id=sl.warehouse_id ORDER BY p.name, w.name'
        )
        items = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження залишків: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return render_template('inventory_stock.html', items=items)


@app.route('/inventory/warehouses', methods=['GET', 'POST'])
@login_required
def inventory_warehouses():
    warehouses = []
    editing_warehouse = None

    edit_id = request.args.get('edit_id')
    if edit_id:
        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT id, name, code, address, contact, is_active FROM warehouses WHERE id=%s LIMIT 1', (edit_id,))
            editing_warehouse = cursor.fetchone()
        except Error as error:
            scoped_flash(f'Помилка завантаження складу: {error}', 'danger')
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()

    if request.method == 'POST':
        warehouse_id = request.form.get('warehouse_id') or None
        name = (request.form.get('name') or '').strip()
        code = (request.form.get('code') or '').strip() or None
        address = (request.form.get('address') or '').strip() or None
        contact = (request.form.get('contact') or '').strip() or None
        is_active = 1 if request.form.get('is_active') == 'on' else 0

        if not name:
            scoped_flash('Назва складу обов’язкова.', 'warning')
        else:
            is_edit = bool(warehouse_id)
            if is_edit and session.get('role') != 'admin':
                scoped_flash('Тільки адміністратор може редагувати склади.', 'danger')
                return redirect(url_for('inventory_warehouses'))

            try:
                connection = get_db_connection()
                cursor = connection.cursor()
                if is_edit:
                    cursor.execute(
                        'UPDATE warehouses SET name=%s, code=%s, address=%s, contact=%s, is_active=%s WHERE id=%s',
                        (name, code, address, contact, is_active, warehouse_id),
                    )
                    scoped_flash('Склад оновлено.', 'success')
                else:
                    cursor.execute(
                        'INSERT INTO warehouses (name, code, address, contact, is_active) VALUES (%s, %s, %s, %s, %s)',
                        (name, code, address, contact, is_active),
                    )
                    scoped_flash('Склад успішно створено.', 'success')
                connection.commit()
                if is_edit:
                    return redirect(url_for('inventory_warehouses'))
                return redirect(get_post_save_redirect(url_for('inventory_warehouses')))
            except Error as error:
                scoped_flash(f'Не вдалося зберегти склад: {format_db_error_message(error)}', 'danger')
            finally:
                if cursor:
                    cursor.close()
                if connection:
                    connection.close()

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT id, name, code, address, contact, is_active FROM warehouses ORDER BY name')
        warehouses = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження складів: {error}', 'danger')
        warehouses = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('warehouse_form.html', warehouses=warehouses, editing_warehouse=editing_warehouse)


@app.route('/inventory/receipt', methods=['GET', 'POST'])
@login_required
def inventory_receipt():
    products = []
    warehouses = []
    suppliers = []
    selected_product_id = request.args.get('product_id') or request.form.get('product_id')

    if request.method == 'GET':
        sort_by, sort_dir = normalize_inventory_history_sort(request.args.get('sort_by'), request.args.get('sort_dir'))
        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT id, name FROM products ORDER BY name')
            products = cursor.fetchall()
            cursor.execute('SELECT id, name FROM warehouses WHERE is_active=1 ORDER BY name')
            warehouses = cursor.fetchall()
            cursor.execute('SELECT id, name FROM companies ORDER BY name')
            suppliers = cursor.fetchall()
            history = fetch_inventory_movement_history(['receipt'], sort_by=sort_by, sort_dir=sort_dir)
        except Error:
            products = []
            warehouses = []
            suppliers = []
            history = []
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        return render_template('receipt_form.html', products=products, warehouses=warehouses, suppliers=suppliers, selected_product_id=selected_product_id, history=history, history_sort_by=sort_by, history_sort_dir=sort_dir)

    product_id = request.form.get('product_id')
    warehouse_id = request.form.get('warehouse_id')
    lot_number = (request.form.get('lot_number') or '').strip()
    manufacture_date = request.form.get('manufacture_date') or None
    expiry_date = request.form.get('expiry_date') or None
    supplier_id = request.form.get('supplier_id') or None
    qty = request.form.get('quantity') or '0'
    notes = request.form.get('notes') or None

    try:
        qty_val = float(qty)
    except (TypeError, ValueError):
        qty_val = 0

    if not product_id or not warehouse_id or not lot_number or not expiry_date or qty_val <= 0:
        scoped_flash('Оберіть препарат, склад, введіть серію, термін придатності та позитивну кількість.', 'warning')
        return redirect(url_for('inventory_receipt'))

    if manufacture_date and expiry_date and not validate_date_range(manufacture_date, expiry_date):
        scoped_flash('Дата виробництва не може бути пізнішою за термін придатності.', 'warning')
        return redirect(url_for('inventory_receipt'))

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute(
            'INSERT INTO batches (product_id, lot_number, manufacture_date, expiry_date, supplier_id, quantity_received, quantity_remaining, warehouse_id, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)',
            (product_id, lot_number, manufacture_date or None, expiry_date or None, supplier_id or None, qty_val, qty_val, warehouse_id, notes),
        )
        batch_id = cursor.lastrowid

        cursor.execute('SELECT id, quantity FROM stock_levels WHERE batch_id=%s AND warehouse_id=%s LIMIT 1', (batch_id, warehouse_id))
        row = cursor.fetchone()
        if row:
            cursor.execute('UPDATE stock_levels SET quantity = quantity + %s WHERE id = %s', (qty_val, row[0]))
        else:
            cursor.execute('INSERT INTO stock_levels (batch_id, warehouse_id, quantity, reserved_quantity) VALUES (%s,%s,%s,0)', (batch_id, warehouse_id, qty_val))

        cursor.execute(
            'INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, to_warehouse_id, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s)',
            ('receipt', product_id, batch_id, qty_val, warehouse_id, session.get('user_id'), notes),
        )

        connection.commit()
        scoped_flash('Прихід створено та запас оновлено.', 'success')
        return redirect(get_post_save_redirect(url_for('inventory_receipt')))
    except Error as error:
        if connection:
            connection.rollback()
        scoped_flash(f'Помилка створення приходу: {format_db_error_message(error)}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(url_for('inventory_receipt'))


@app.route('/inventory/shipment', methods=['GET', 'POST'])
@login_required
def inventory_shipment():
    products = []
    warehouses = []
    if request.method == 'GET':
        sort_by, sort_dir = normalize_inventory_history_sort(request.args.get('sort_by'), request.args.get('sort_dir'))
        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT id, name FROM products ORDER BY name')
            products = cursor.fetchall()
            cursor.execute('SELECT id, name FROM warehouses WHERE is_active=1 ORDER BY name')
            warehouses = cursor.fetchall()
            history = fetch_inventory_movement_history(['shipment'], sort_by=sort_by, sort_dir=sort_dir)
        except Error:
            products = []
            warehouses = []
            history = []
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        return render_template('shipment_form.html', products=products, warehouses=warehouses, history=history, history_sort_by=sort_by, history_sort_dir=sort_dir)

    # POST
    product_id = request.form.get('product_id')
    warehouse_id = request.form.get('warehouse_id')
    qty = request.form.get('quantity') or '0'
    customer = request.form.get('customer') or None
    notes = request.form.get('notes') or None
    try:
        qty_val = float(qty)
    except (TypeError, ValueError):
        qty_val = 0

    if qty_val <= 0:
        scoped_flash('Невірна кількість.', 'warning')
        return redirect(url_for('inventory_shipment'))

    allocations = allocate_stock(product_id, qty_val, warehouse_id)
    if not allocations:
        scoped_flash('Недостатньо запасів для відвантаження.', 'danger')
        return redirect(url_for('inventory_shipment'))

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        for stock_id, batch_id, take in allocations:
            cursor.execute('UPDATE stock_levels SET quantity = quantity - %s WHERE id = %s', (take, stock_id))
            cursor.execute('UPDATE batches SET quantity_remaining = quantity_remaining - %s WHERE id = %s', (take, batch_id))
            cursor.execute('INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, related_document, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)', ('shipment', product_id, batch_id, take, warehouse_id or None, customer, session.get('user_id'), notes))
        connection.commit()
        scoped_flash('Відвантаження виконано.', 'success')
    except Error as error:
        scoped_flash(f'Помилка при відвантаженні: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(get_post_save_redirect(url_for('inventory_shipment')))


@app.route('/inventory/transfer', methods=['GET', 'POST'])
@login_required
def inventory_transfer():
    products = []
    warehouses = []
    if request.method == 'GET':
        sort_by, sort_dir = normalize_inventory_history_sort(request.args.get('sort_by'), request.args.get('sort_dir'))
        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT id, name FROM products ORDER BY name')
            products = cursor.fetchall()
            cursor.execute('SELECT id, name FROM warehouses WHERE is_active=1 ORDER BY name')
            warehouses = cursor.fetchall()
            history = fetch_inventory_movement_history(['transfer'], sort_by=sort_by, sort_dir=sort_dir)
        except Error:
            products = []
            warehouses = []
            history = []
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        return render_template('transfer_form.html', products=products, warehouses=warehouses, history=history, history_sort_by=sort_by, history_sort_dir=sort_dir)

    product_id = request.form.get('product_id')
    from_wh = request.form.get('from_warehouse_id')
    to_wh = request.form.get('to_warehouse_id')
    qty = request.form.get('quantity') or '0'
    notes = request.form.get('notes') or None
    try:
        qty_val = float(qty)
    except (TypeError, ValueError):
        qty_val = 0

    if qty_val <= 0 or not to_wh or not from_wh or to_wh == from_wh:
        scoped_flash('Невірні дані для переміщення.', 'warning')
        return redirect(url_for('inventory_transfer'))

    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        stock_rows = fetch_available_stock_rows(product_id, cursor)
        actions, target_warehouse_id, error = build_order_transfer_plan(stock_rows, qty_val, target_warehouse_id=to_wh)
        if error:
            scoped_flash(error, 'danger')
            return redirect(url_for('inventory_transfer'))

        if not actions:
            scoped_flash('Немає доступних запасів для переміщення.', 'warning')
            return redirect(url_for('inventory_transfer'))

        cursor = connection.cursor()
        for action in actions:
            reserved_quantity = float(action.get('reserved_quantity') or 0)
            cursor.execute(
                'UPDATE stock_levels SET quantity = quantity - %s, reserved_quantity = GREATEST(0, reserved_quantity - %s) WHERE id = %s',
                (action['quantity'], reserved_quantity, action['stock_id']),
            )
            cursor.execute(
                'SELECT id FROM stock_levels WHERE batch_id=%s AND warehouse_id=%s LIMIT 1',
                (action['batch_id'], action['to_warehouse_id']),
            )
            row = cursor.fetchone()
            if row:
                cursor.execute(
                    'UPDATE stock_levels SET quantity = quantity + %s, reserved_quantity = reserved_quantity + %s WHERE id = %s',
                    (action['quantity'], reserved_quantity, row[0]),
                )
            else:
                cursor.execute(
                    'INSERT INTO stock_levels (batch_id, warehouse_id, quantity, reserved_quantity) VALUES (%s,%s,%s,%s)',
                    (action['batch_id'], action['to_warehouse_id'], action['quantity'], reserved_quantity),
                )

            cursor.execute(
                'INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, to_warehouse_id, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)',
                ('transfer', product_id, action['batch_id'], action['quantity'], action['from_warehouse_id'], action['to_warehouse_id'], session.get('user_id'), notes),
            )

        connection.commit()
        scoped_flash('Переміщення виконано.', 'success')
    except Error as error:
        if connection:
            connection.rollback()
        scoped_flash(f'Помилка при переміщенні: {format_db_error_message(error)}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(get_post_save_redirect(url_for('inventory_stock')))


@app.route('/inventory/reserve', methods=['GET', 'POST'])
@login_required
def inventory_reserve():
    products = []
    warehouses = []
    if request.method == 'GET':
        sort_by, sort_dir = normalize_inventory_history_sort(request.args.get('sort_by'), request.args.get('sort_dir'))
        try:
            connection = get_db_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute('SELECT id, name FROM products ORDER BY name')
            products = cursor.fetchall()
            cursor.execute('SELECT id, name FROM warehouses WHERE is_active=1 ORDER BY name')
            warehouses = cursor.fetchall()
            history = fetch_inventory_movement_history(['reserve'], sort_by=sort_by, sort_dir=sort_dir)
        except Error:
            products = []
            warehouses = []
            history = []
        finally:
            if cursor:
                cursor.close()
            if connection:
                connection.close()
        return render_template('reserve_form.html', products=products, warehouses=warehouses, history=history, history_sort_by=sort_by, history_sort_dir=sort_dir)

    product_id = request.form.get('product_id')
    warehouse_id = request.form.get('warehouse_id')
    qty = request.form.get('quantity') or '0'
    reason = request.form.get('reason') or None
    try:
        qty_val = float(qty)
    except (TypeError, ValueError):
        qty_val = 0

    if qty_val <= 0:
        scoped_flash('Невірна кількість.', 'warning')
        return redirect(url_for('inventory_reserve'))

    allocations = allocate_stock(product_id, qty_val, warehouse_id)
    if not allocations:
        scoped_flash('Недостатньо доступних запасів для резерву.', 'danger')
        return redirect(url_for('inventory_reserve'))

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        for stock_id, batch_id, take in allocations:
            cursor.execute('UPDATE stock_levels SET reserved_quantity = reserved_quantity + %s WHERE id = %s', (take, stock_id))
            cursor.execute('INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s)', ('reserve', product_id, batch_id, take, warehouse_id or None, session.get('user_id'), reason))
        connection.commit()
        scoped_flash('Резерв створено.', 'success')
    except Error as error:
        scoped_flash(f'Помилка при створенні резерву: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(get_post_save_redirect(url_for('inventory_reserve')))


def serialize_updated_at(value):
    if value is None:
        return ''
    if isinstance(value, datetime):
        return value.isoformat()
    return str(value).strip()


def normalize_updated_at_for_comparison(value):
    if value is None:
        return None

    if isinstance(value, datetime):
        normalized = value
    else:
        text = str(value).strip()
        if not text:
            return None

        try:
            normalized = datetime.fromisoformat(text.replace('Z', '+00:00'))
        except ValueError:
            return text

    if normalized.tzinfo is not None:
        normalized = normalized.astimezone(timezone.utc).replace(tzinfo=None)

    return normalized.replace(microsecond=0)


def has_update_conflict(current_updated_at, expected_updated_at):
    if not expected_updated_at:
        return True

    current_norm = normalize_updated_at_for_comparison(current_updated_at)
    expected_norm = normalize_updated_at_for_comparison(expected_updated_at)
    if current_norm is None or expected_norm is None:
        return serialize_updated_at(current_updated_at) != str(expected_updated_at).strip()

    return current_norm != expected_norm


def serialize_order_updated_at(value):
    return serialize_updated_at(value)


def has_order_update_conflict(current_updated_at, expected_updated_at):
    return has_update_conflict(current_updated_at, expected_updated_at)


def get_order(order_id):
    order = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT o.*, c.name AS company_name, u.username AS created_by_name FROM pharma_orders o LEFT JOIN companies c ON o.company_id=c.id LEFT JOIN users u ON o.created_by=u.id WHERE o.id=%s LIMIT 1', (order_id,))
        order = cursor.fetchone()
    except Error:
        order = None
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return order


def get_order_items(order_id):
    items = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT oi.*, p.name AS product_name FROM pharma_order_items oi LEFT JOIN products p ON oi.product_id=p.id WHERE oi.order_id=%s ORDER BY oi.id', (order_id,))
        items = cursor.fetchall()
    except Error:
        items = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return items


def get_order_status_history(order_id):
    history = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT h.*, u.username AS changed_by_name FROM pharma_order_status_history h LEFT JOIN users u ON h.changed_by=u.id WHERE h.order_id=%s ORDER BY h.changed_at DESC', (order_id,))
        history = cursor.fetchall()
    except Error:
        history = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return history


def get_order_inventory_movements(order_id):
    movements = []
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            '''
            SELECT im.*, p.name AS product_name,
                   sf.name AS from_warehouse_name,
                   st.name AS to_warehouse_name
            FROM inventory_movements im
            LEFT JOIN products p ON p.id = im.product_id
            LEFT JOIN warehouses sf ON sf.id = im.from_warehouse_id
            LEFT JOIN warehouses st ON st.id = im.to_warehouse_id
            WHERE im.related_document = %s
            ORDER BY im.performed_at DESC
            ''',
            (f'ORDER-{order_id}',),
        )
        movements = cursor.fetchall()
    except Error:
        movements = []
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return movements


def append_order_status(order_id, from_status, to_status, user_id, notes=None, connection=None):
    owns_connection = connection is None
    cursor = None
    try:
        if owns_connection:
            connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute('INSERT INTO pharma_order_status_history (order_id, from_status, to_status, changed_by, notes) VALUES (%s,%s,%s,%s,%s)', (order_id, from_status, to_status, user_id, notes))
        if owns_connection:
            connection.commit()
    finally:
        if cursor:
            cursor.close()
        if owns_connection and connection:
            connection.close()


def release_order_reservations(order_id):
    items = get_order_items(order_id)
    if not items:
        return False, 'Немає товарів для розблокування.'

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        for item in items:
            allocations = allocate_reserved_stock(item['product_id'], float(item['quantity']))
            if not allocations:
                continue
            for stock_id, batch_id, qty in allocations:
                cursor.execute('UPDATE stock_levels SET reserved_quantity = GREATEST(0, reserved_quantity - %s) WHERE id = %s', (qty, stock_id))
                cursor.execute('INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, performed_by, notes) VALUES (%s,%s,%s,%s,%s,%s,%s)', ('release', item['product_id'], batch_id, qty, None, session.get('user_id'), f"Order {order_id} release"))
        connection.commit()
        return True, None
    except Error as error:
        return False, str(error)
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def reserve_order_stock(order_id):
    order = get_order(order_id)
    if not order:
        return False, 'Замовлення не знайдено.'
    items = get_order_items(order_id)
    if not items:
        return False, 'Немає товарів для резервування.'

    allocations = []
    try:
        for item in items:
            alloc = allocate_stock(item['product_id'], float(item['quantity']))
            if not alloc:
                return False, f"Недостатньо запасів для продукту {item['product_name']}"
            allocations.append((item, alloc))
    except Exception as exc:
        return False, str(exc)

    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        for item, alloc in allocations:
            for stock_id, batch_id, qty in alloc:
                cursor.execute('UPDATE stock_levels SET reserved_quantity = reserved_quantity + %s WHERE id = %s', (qty, stock_id))
                cursor.execute('INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, performed_by, notes, related_document) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)', ('reserve', item['product_id'], batch_id, qty, None, session.get('user_id'), f"Order {order_id} reserve", f"ORDER-{order_id}"))
        connection.commit()
        return True, None
    except Error as error:
        return False, str(error)
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


def ship_order(order_id):
    items = get_order_items(order_id)
    if not items:
        return False, 'Немає товарів для відвантаження.'
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        for item in items:
            allocations = allocate_reserved_stock(item['product_id'], float(item['quantity']))
            if not allocations:
                allocations = allocate_stock(item['product_id'], float(item['quantity']))
            if not allocations:
                return False, f"Недостатньо запасів для продукту {item['product_name']}"
            for stock_id, batch_id, qty in allocations:
                cursor.execute('UPDATE stock_levels SET quantity = quantity - %s, reserved_quantity = GREATEST(0, reserved_quantity - %s) WHERE id = %s', (qty, qty, stock_id))
                cursor.execute('UPDATE batches SET quantity_remaining = quantity_remaining - %s WHERE id = %s', (qty, batch_id))
                cursor.execute('INSERT INTO inventory_movements (movement_type, product_id, batch_id, quantity, from_warehouse_id, performed_by, notes, related_document) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)', ('shipment', item['product_id'], batch_id, qty, None, session.get('user_id'), f"Order {order_id} ship", f"ORDER-{order_id}"))
        connection.commit()
        return True, None
    except Error as error:
        return False, str(error)
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


@app.route('/orders')
@login_required
def orders_list():
    orders = []
    cursor = None
    connection = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT o.id, o.order_number, o.status, o.total_amount, o.currency, o.created_at, c.name AS company_name FROM pharma_orders o LEFT JOIN companies c ON o.company_id=c.id ORDER BY o.created_at DESC')
        orders = cursor.fetchall()
    except Error as error:
        scoped_flash(f'Помилка завантаження замовлень: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return render_template('orders_list.html', orders=orders)


def get_order_form_context():
    products = []
    companies = []
    price_lists = []
    price_lookup = {}

    cursor = None
    connection = None
    try:
        ensure_pricing_tables_exist()
        ensure_products_default_price_column_exists()
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        current_date = date.today().isoformat()
        cursor.execute(
            '''
            SELECT id, name, type, valid_from, valid_to
            FROM price_lists
            WHERE (valid_from IS NULL OR valid_from <= %s)
              AND (valid_to IS NULL OR valid_to >= %s)
            ORDER BY name
            ''',
            (current_date, current_date),
        )
        price_lists = cursor.fetchall()
        cursor.execute('SELECT id, name, default_price FROM products ORDER BY name')
        products = cursor.fetchall()
        cursor.execute('SELECT id, name FROM companies ORDER BY name')
        companies = cursor.fetchall()

        for price_list in price_lists:
            items = get_price_list_items(price_list['id'])
            price_lookup[str(price_list['id'])] = {}
            for item in items:
                price_lookup[str(price_list['id'])][str(item.get('product_id'))] = {
                    'price': float(item.get('price') or 0),
                    'currency': item.get('currency') or 'UAH',
                    'discount_percent': float(item.get('discount_percent') or 0),
                }
    except Error:
        products = []
        companies = []
        price_lists = []
        price_lookup = {}
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return products, companies, price_lists, price_lookup


def parse_order_items_from_request():
    items = []
    for idx in range(1, 11):
        product_id = request.form.get(f'product_{idx}')
        quantity = request.form.get(f'quantity_{idx}')
        unit_price = request.form.get(f'price_{idx}')
        if product_id and quantity:
            try:
                qty_val = float(quantity)
                price_val = float(unit_price or 0)
            except ValueError:
                continue
            if qty_val <= 0:
                continue
            items.append({
                'product_id': int(product_id),
                'quantity': qty_val,
                'unit_price': price_val,
                'line_total': round(qty_val * price_val, 2),
            })
    return items


def can_edit_order(order):
    if not order:
        return False
    current_user_id = session.get('user_id')
    if session.get('role') == 'admin':
        return True
    return order.get('created_by') == current_user_id


@app.route('/orders/new', methods=['GET', 'POST'])
@login_required
def orders_new():
    products, companies, price_lists, price_lookup = get_order_form_context()

    if request.method == 'GET':
        return render_template('order_form.html', products=products, companies=companies, price_lists=price_lists, price_lookup_json=json.dumps(price_lookup), order=None, items=[])

    items = parse_order_items_from_request()
    if not items:
        scoped_flash('Будь ласка, додайте хоча б один товар до замовлення.', 'warning')
        return redirect(url_for('orders_new'))

    order_number = f"ORD-{uuid.uuid4().hex[:12].upper()}"
    total_amount = sum(item['line_total'] for item in items)
    company_id = request.form.get('company_id') or None
    notes = request.form.get('notes') or None
    cursor = None
    connection = None
    query_cursor = None
    stock_plans = []
    try:
        ensure_pharma_order_tables_exist()
        ensure_pharma_documents_tables_exist()
        connection = get_db_connection()
        query_cursor = connection.cursor(dictionary=True)

        for item in items:
            stock_rows = fetch_available_stock_rows(item['product_id'], query_cursor)
            actions, target_warehouse_id, error = build_order_transfer_plan(stock_rows, item['quantity'])
            if error:
                scoped_flash(error, 'danger')
                return redirect(url_for('orders_new'))
            stock_plans.append({
                'product_id': item['product_id'],
                'actions': actions,
                'target_warehouse_id': target_warehouse_id,
            })

        write_cursor = connection.cursor()
        cursor = write_cursor
        cursor.execute(
            'INSERT INTO pharma_orders (order_number, company_id, created_by, status, total_amount, currency, notes) VALUES (%s,%s,%s,%s,%s,%s,%s)',
            (order_number, company_id, session.get('user_id'), 'Draft', total_amount, 'UAH', notes),
        )
        order_id = cursor.lastrowid

        for item in items:
            cursor.execute(
                'INSERT INTO pharma_order_items (order_id, product_id, quantity, unit_price, line_total, notes) VALUES (%s,%s,%s,%s,%s,%s)',
                (order_id, item['product_id'], item['quantity'], item['unit_price'], item['line_total'], None),
            )

        invoice_number = f"INV-{order_number}"
        cursor.execute(
            '''
            INSERT INTO pharma_documents (order_id, company_id, doc_type, doc_number, status, total_amount, currency, due_date, notes, created_by)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            ''',
            (order_id, company_id, 'invoice', invoice_number, 'Draft', round(total_amount, 2), 'UAH', None, notes, session.get('user_id')),
        )
        document_id = cursor.lastrowid

        for item in items:
            cursor.execute(
                'INSERT INTO pharma_document_items (document_id, product_id, quantity, unit_price, line_total, notes) VALUES (%s,%s,%s,%s,%s,%s)',
                (document_id, item['product_id'], item['quantity'], item['unit_price'], item['line_total'], None),
            )

        if company_id and round(total_amount, 2) > 0:
            cursor.execute(
                'INSERT INTO pharma_accounts_receivable (company_id, document_id, amount_due, amount_paid, balance, due_date, status, notes) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)',
                (company_id, document_id, round(total_amount, 2), 0, round(total_amount, 2), None, 'open', notes),
            )

        for plan in stock_plans:
            apply_order_transfer_plan(plan['actions'], plan['product_id'], order_id, cursor, session.get('user_id'))

        connection.commit()
        scoped_flash('Замовлення створено.', 'success')
        return redirect(get_post_save_redirect(url_for('orders_view', order_id=order_id)))
    except Error as error:
        if connection:
            connection.rollback()
        scoped_flash(f'Помилка створення замовлення: {format_db_error_message(error)}', 'danger')
    finally:
        if query_cursor:
            query_cursor.close()
        if cursor:
            cursor.close()
        if connection:
            connection.close()
    return redirect(url_for('orders_new'))


@app.route('/orders/edit/<int:order_id>', methods=['GET', 'POST'])
@login_required
def orders_edit(order_id):
    order = get_order(order_id)
    if not order:
        scoped_flash('Замовлення не знайдено.', 'danger')
        return redirect(url_for('orders_list'))

    if not can_edit_order(order):
        scoped_flash('Недостатньо прав для редагування замовлення.', 'danger')
        return redirect(url_for('orders_view', order_id=order_id))

    products, companies, price_lists, price_lookup = get_order_form_context()
    items = get_order_items(order_id)
    active_price_list_id = None

    prepared_items = []
    for item in items:
        product_id_key = str(item.get('product_id'))
        effective_price = float(item.get('unit_price') or 0)
        for price_list_id, entries in price_lookup.items():
            price_entry = entries.get(product_id_key)
            if not price_entry:
                continue
            active_price_list_id = active_price_list_id or price_list_id
            if effective_price <= 0:
                base_price = float(price_entry.get('price') or 0)
                discount_percent = float(price_entry.get('discount_percent') or 0)
                effective_price = round(base_price * (1 - discount_percent / 100), 2)
            break

        quantity = float(item.get('quantity') or 0)
        item['unit_price'] = effective_price
        item['line_total'] = round(quantity * effective_price, 2)
        prepared_items.append(item)

    if request.method == 'GET':
        return render_template('order_form.html', products=products, companies=companies, price_lists=price_lists, price_lookup_json=json.dumps(price_lookup), order=order, items=prepared_items, active_price_list_id=active_price_list_id)

    company_id = request.form.get('company_id') or None
    notes = request.form.get('notes') or None
    expected_updated_at = request.form.get('expected_updated_at')
    items = parse_order_items_from_request()

    if not items:
        scoped_flash('Будь ласка, додайте хоча б один товар до замовлення.', 'warning')
        return render_template('order_form.html', products=products, companies=companies, price_lists=price_lists, price_lookup_json=json.dumps(price_lookup), order=order, items=items)

    total_amount = sum(item['line_total'] for item in items)
    cursor = None
    connection = None
    try:
        ensure_pharma_order_tables_exist()
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT id, updated_at FROM pharma_orders WHERE id=%s FOR UPDATE', (order_id,))
        locked_order = cursor.fetchone()
        if not locked_order:
            scoped_flash('Замовлення не знайдено.', 'danger')
            return redirect(url_for('orders_list'))

        if has_order_update_conflict(locked_order.get('updated_at'), expected_updated_at):
            scoped_flash('Замовлення було змінено іншим користувачем. Перезавантажте сторінку та повторіть спробу.', 'warning')
            return redirect(url_for('orders_edit', order_id=order_id))

        cursor.execute('UPDATE pharma_orders SET company_id=%s, total_amount=%s, currency=%s, notes=%s WHERE id=%s', (company_id, total_amount, 'UAH', notes, order_id))
        cursor.execute('DELETE FROM pharma_order_items WHERE order_id=%s', (order_id,))
        for item in items:
            cursor.execute('INSERT INTO pharma_order_items (order_id, product_id, quantity, unit_price, line_total, notes) VALUES (%s,%s,%s,%s,%s,%s)', (order_id, item['product_id'], item['quantity'], item['unit_price'], item['line_total'], None))
        connection.commit()
        scoped_flash('Замовлення оновлено.', 'success')
        return redirect(get_post_save_redirect(url_for('orders_view', order_id=order_id)))
    except Error as error:
        if connection:
            connection.rollback()
        scoped_flash(f'Помилка оновлення замовлення: {format_db_error_message(error)}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return render_template('order_form.html', products=products, companies=companies, price_lists=price_lists, price_lookup_json=json.dumps(price_lookup), order=order, items=items)


@app.route('/orders/view/<int:order_id>')
@login_required
def orders_view(order_id):
    order = get_order(order_id)
    if not order:
        scoped_flash('Замовлення не знайдено.', 'danger')
        return redirect(url_for('orders_list'))
    items = get_order_items(order_id)
    history = get_order_status_history(order_id)
    movements = get_order_inventory_movements(order_id)
    return render_template('order_view.html', order=order, items=items, history=history, movements=movements, can_edit_order=can_edit_order(order))


@app.route('/orders/change-status/<int:order_id>', methods=['POST'])
@login_required
def orders_change_status(order_id):
    new_status = request.form.get('status')
    notes = request.form.get('notes') or None
    order = get_order(order_id)
    if not order:
        scoped_flash('Замовлення не знайдено.', 'danger')
        return redirect(url_for('orders_list'))

    valid_transitions = {
        'Draft': ['Approved', 'Cancelled'],
        'Approved': ['Reserved', 'Cancelled'],
        'Reserved': ['Shipped', 'Cancelled'],
        'Shipped': ['Delivered', 'Cancelled'],
        'Delivered': ['Closed'],
        'Closed': [],
        'Cancelled': []
    }

    current_status = order['status']
    if new_status not in valid_transitions.get(current_status, []):
        scoped_flash('Недопустимий перехід статусу.', 'danger')
        return redirect(url_for('orders_view', order_id=order_id))

    cursor = None
    connection = None
    try:
        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute('SELECT * FROM pharma_orders WHERE id=%s FOR UPDATE', (order_id,))
        locked_order = cursor.fetchone()
        if not locked_order:
            scoped_flash('Замовлення не знайдено.', 'danger')
            return redirect(url_for('orders_list'))

        current_status = locked_order['status']
        if new_status not in valid_transitions.get(current_status, []):
            scoped_flash('Недопустимий перехід статусу.', 'danger')
            return redirect(url_for('orders_view', order_id=order_id))

        if current_status == 'Reserved' and new_status == 'Cancelled':
            ok, error = release_order_reservations(order_id)
            if not ok:
                scoped_flash(f'Не вдалося скасувати резерви: {error}', 'danger')
                return redirect(url_for('orders_view', order_id=order_id))

        if new_status == 'Reserved':
            ok, error = reserve_order_stock(order_id)
            if not ok:
                scoped_flash(f'Не вдалося зарезервувати запаси: {error}', 'danger')
                return redirect(url_for('orders_view', order_id=order_id))
        if new_status == 'Shipped':
            ok, error = ship_order(order_id)
            if not ok:
                scoped_flash(f'Не вдалося відвантажити замовлення: {error}', 'danger')
                return redirect(url_for('orders_view', order_id=order_id))

        if notes:
            existing_notes = locked_order.get('notes') or ''
            combined_notes = notes if not existing_notes else f"{existing_notes}\n\n{notes}"
            cursor.execute('UPDATE pharma_orders SET notes = %s WHERE id = %s', (combined_notes, order_id))
        cursor.execute('UPDATE pharma_orders SET status = %s WHERE id = %s', (new_status, order_id))
        append_order_status(order_id, current_status, new_status, session.get('user_id'), notes, connection=connection)
        connection.commit()
        scoped_flash(f'Статус змінено на {new_status}.', 'success')
    except Error as error:
        if connection:
            connection.rollback()
        scoped_flash(f'Помилка зміни статусу: {error}', 'danger')
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

    return redirect(url_for('orders_view', order_id=order_id))


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


if __name__ == "__main__":
    # Start background scheduler for expiry alerts
    try:
        scheduler = BackgroundScheduler()
        # run once immediately and then every 24 hours
        scheduler.add_job(check_expiry_and_log, 'interval', days=1, next_run_time=datetime.now())
        scheduler.start()
    except Exception:
        pass

    app.run(debug=True, host="0.0.0.0", port=5000)




