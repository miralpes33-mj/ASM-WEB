import csv
import io
import json
import os
import re
import shutil
import sqlite3
import subprocess
import tempfile
import unicodedata
from collections import Counter
from datetime import datetime
from functools import wraps

from flask import Flask, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

# Optional OCR packages for reading names from uploaded photos:
# pip install pillow pytesseract (and install Tesseract OCR on your OS)
try:
    from PIL import Image
    import pytesseract

    configured_tesseract = os.environ.get("TESSERACT_CMD")
    windows_tesseract = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
    if configured_tesseract:
        pytesseract.pytesseract.tesseract_cmd = configured_tesseract
    elif os.path.exists(windows_tesseract):
        pytesseract.pytesseract.tesseract_cmd = windows_tesseract
    OCR_AVAILABLE = True
except ImportError:
    Image = None
    pytesseract = None
    OCR_AVAILABLE = False

# Optional document/spreadsheet readers:
# pip install openpyxl python-docx pypdf
try:
    import openpyxl

    XLSX_AVAILABLE = True
except ImportError:
    openpyxl = None
    XLSX_AVAILABLE = False

try:
    import docx

    DOCX_AVAILABLE = True
except ImportError:
    docx = None
    DOCX_AVAILABLE = False

try:
    from pypdf import PdfReader

    PDF_AVAILABLE = True
except ImportError:
    PdfReader = None
    PDF_AVAILABLE = False

app = Flask(__name__)
app.secret_key = os.environ.get("AMS_SECRET_KEY", "ams_capstone_secret_key_2026")
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "students.db")
PROFILE_UPLOAD_DIR = os.path.join(BASE_DIR, "static", "uploads")
os.makedirs(PROFILE_UPLOAD_DIR, exist_ok=True)

ALLOWED_PROFILE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}
VALID_PALETTES = {"rose", "blue", "terracotta", "gold", "mauve"}
LEGACY_PALETTE_MAP = {
    "Navy Blue": "rose",
    "Teal": "blue",
    "Purple": "mauve",
    "Green": "terracotta",
}

DEFAULT_COMPONENTS = [
    {
        "name": "Written Work",
        "weight": 25.0,
        "item_count": 3,
        "default_max_score": 20.0,
        "item_totals": [20.0, 20.0, 20.0],
    },
    {
        "name": "Performance Task",
        "weight": 40.0,
        "item_count": 2,
        "default_max_score": 50.0,
        "item_totals": [50.0, 50.0],
    },
    {
        "name": "Quizzes",
        "weight": 15.0,
        "item_count": 3,
        "default_max_score": 15.0,
        "item_totals": [15.0, 15.0, 15.0],
    },
    {
        "name": "Final",
        "weight": 20.0,
        "item_count": 1,
        "default_max_score": 100.0,
        "item_totals": [100.0],
    },
]

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}
TEXT_EXTENSIONS = {".csv", ".txt"}
EXCEL_EXTENSIONS = {".xlsx", ".xlsm"}
DOCX_EXTENSIONS = {".docx"}
PDF_EXTENSIONS = {".pdf"}
LEGACY_EXCEL_EXTENSIONS = {".xls"}
LEGACY_WORD_EXTENSIONS = {".doc"}

NON_NAME_WORDS = {
    "student", "students", "name", "names", "full", "first", "last", "middle",
    "surname", "given", "id", "no", "number", "email", "address", "section",
    "course", "subject", "schedule", "room", "time", "date", "year", "grade",
    "grades", "score", "scores", "total", "average", "remarks", "status",
    "attendance", "homework", "exam", "exams", "quiz", "quizzes", "project",
    "tupm", "btle", "bscs", "bsit", "bse", "bsa", "print", "page", "list",
    "roster", "class", "classes", "instructor", "teacher", "prof", "professor",
    "male", "female", "gender", "age", "contact", "phone", "mobile",
    "concepts", "strategies", "illustration", "drawing", "tools", "techniques",
    "laboratory", "lab", "misinformation", "enrolled", "alphabetical",
}

NAME_HEADERS = {
    "name", "student name", "full name", "student full name",
    "learner name", "complete name",
}
SECTION_HEADERS = {
    "section", "year section", "year and section", "class",
    "class section", "program section", "course section",
}


# ==========================================
# SQLITE CONNECTION & PERSISTENT INIT
# ==========================================

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS user_account (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            username TEXT NOT NULL,
            password TEXT NOT NULL,
            full_name TEXT NOT NULL,
            email TEXT NOT NULL,
            role TEXT NOT NULL,
            notif_announcements INTEGER NOT NULL DEFAULT 1,
            notif_attendance INTEGER NOT NULL DEFAULT 1,
            notif_system INTEGER NOT NULL DEFAULT 1,
            theme_mode TEXT NOT NULL DEFAULT 'Light Mode',
            theme_color TEXT NOT NULL DEFAULT 'rose',
            language TEXT NOT NULL DEFAULT 'English'
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS classes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT NOT NULL,
            name TEXT NOT NULL,
            shift TEXT NOT NULL DEFAULT 'Morning',
            section_label TEXT NOT NULL DEFAULT 'Morning Section',
            schedule TEXT NOT NULL DEFAULT 'TBA',
            room TEXT NOT NULL DEFAULT 'TBA',
            students INTEGER NOT NULL DEFAULT 0
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS grading_components (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            weight REAL NOT NULL DEFAULT 0,
            item_count INTEGER NOT NULL DEFAULT 1,
            default_max_score REAL NOT NULL DEFAULT 20,
            item_max_scores TEXT NOT NULL DEFAULT '[]',
            sort_order INTEGER NOT NULL DEFAULT 0,
            FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE
        )
    """)

    existing_comp_cols = {
        row["name"] for row in cur.execute("PRAGMA table_info(grading_components)").fetchall()
    }
    if "item_count" not in existing_comp_cols:
        cur.execute(
            "ALTER TABLE grading_components ADD COLUMN item_count INTEGER NOT NULL DEFAULT 1"
        )
    if "default_max_score" not in existing_comp_cols:
        cur.execute(
            "ALTER TABLE grading_components ADD COLUMN default_max_score REAL NOT NULL DEFAULT 20"
        )
    if "item_max_scores" not in existing_comp_cols:
        cur.execute(
            "ALTER TABLE grading_components ADD COLUMN item_max_scores TEXT NOT NULL DEFAULT '[]'"
        )

    cur.execute("""
        CREATE TABLE IF NOT EXISTS enrolled_students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_id INTEGER NOT NULL,
            student_no TEXT NOT NULL,
            name TEXT NOT NULL,
            email TEXT NOT NULL DEFAULT '',
            year_section TEXT NOT NULL DEFAULT '',
            FOREIGN KEY (class_id) REFERENCES classes(id) ON DELETE CASCADE
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS student_grades (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            component_name TEXT NOT NULL,
            score REAL NOT NULL DEFAULT 0.0,
            FOREIGN KEY (student_id) REFERENCES enrolled_students(id) ON DELETE CASCADE,
            UNIQUE (student_id, component_name)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS messages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sender TEXT NOT NULL,
            initials TEXT NOT NULL,
            subject TEXT NOT NULL,
            body TEXT NOT NULL,
            time TEXT NOT NULL,
            unread INTEGER NOT NULL DEFAULT 1,
            archived INTEGER NOT NULL DEFAULT 0
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            full_name TEXT NOT NULL DEFAULT 'Instructor',
            email TEXT NOT NULL DEFAULT '',
            role TEXT NOT NULL DEFAULT 'Instructor',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    user_columns = {row["name"] for row in cur.execute("PRAGMA table_info(users)").fetchall()}
    user_migrations = {
        "notif_announcements": "INTEGER NOT NULL DEFAULT 1",
        "notif_attendance": "INTEGER NOT NULL DEFAULT 1",
        "notif_system": "INTEGER NOT NULL DEFAULT 1",
        "theme_mode": "TEXT NOT NULL DEFAULT 'Light Mode'",
        "theme_color": "TEXT NOT NULL DEFAULT 'rose'",
        "language": "TEXT NOT NULL DEFAULT 'English'",
        "profile_image": "TEXT NOT NULL DEFAULT ''",
    }
    for column, definition in user_migrations.items():
        if column not in user_columns:
            cur.execute(f"ALTER TABLE users ADD COLUMN {column} {definition}")

    cur.execute(
        "UPDATE users SET theme_color='rose' WHERE theme_color IS NULL OR theme_color='' OR theme_color='Navy Blue'"
    )
    cur.execute("UPDATE users SET theme_color='blue' WHERE theme_color='Teal'")
    cur.execute("UPDATE users SET theme_color='mauve' WHERE theme_color='Purple'")
    cur.execute("UPDATE users SET theme_color='terracotta' WHERE theme_color='Green'")

    if not cur.execute("SELECT id FROM users LIMIT 1").fetchone():
        cur.execute(
            """
            INSERT INTO users (username, password_hash, full_name, email, role)
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                "admin",
                generate_password_hash("password123"),
                "Teacher Admin",
                "teacher@ams.edu.ph",
                "Administrator",
            ),
        )

    if not cur.execute("SELECT id FROM user_account WHERE id = 1").fetchone():
        cur.execute(
            """
            INSERT INTO user_account (
                id, username, password, full_name, email, role,
                notif_announcements, notif_attendance, notif_system,
                theme_mode, theme_color, language
            )
            VALUES (
                1, 'admin', 'password123', 'Teacher Admin', 'teacher@ams.edu.ph', 'Administrator',
                1, 1, 1,
                'Light Mode', 'rose', 'English'
            )
            """
        )

    conn.commit()
    conn.close()


init_db()


# ==========================================
# HELPER FUNCTIONS & AUTH DECORATOR
# ==========================================

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)

    return decorated_function


def format_num(value):
    """Display integers cleanly without trailing .0 (e.g., 20.0 -> 20, 12.5 -> 12.5)."""
    try:
        num = float(value)
    except (TypeError, ValueError):
        return 0
    return int(num) if num.is_integer() else round(num, 2)


def _compute_initials(name_text: str, fallback: str = "U") -> str:
    cleaned = (name_text or "").strip()
    if not cleaned:
        return fallback
    parts = cleaned.split()
    if len(parts) >= 2:
        return (parts[0][0] + parts[-1][0]).upper()
    return cleaned[:1].upper() or fallback


def _normalize_palette(raw_palette: str | None) -> str:
    palette = LEGACY_PALETTE_MAP.get(raw_palette or "", raw_palette or "rose")
    return palette if palette in VALID_PALETTES else "rose"


def sync_student_counts(conn):
    conn.execute("""
        UPDATE classes
        SET students = (
            SELECT COUNT(*)
            FROM enrolled_students
            WHERE enrolled_students.class_id = classes.id
        )
    """)
    conn.commit()


def get_unread_count(conn):
    row = conn.execute(
        "SELECT COUNT(*) AS cnt FROM messages WHERE unread = 1 AND archived = 0"
    ).fetchone()
    return row["cnt"] if row else 0


def format_time_12h(time_24):
    try:
        return datetime.strptime(time_24, "%H:%M").strftime("%I:%M %p")
    except ValueError:
        return time_24


def _normalize_item_totals(count, default_max, raw_json):
    """Build a list of per-item max scores of length `count`."""
    try:
        parsed = json.loads(raw_json) if isinstance(raw_json, str) else list(raw_json or [])
    except (TypeError, ValueError):
        parsed = []

    fallback = float(default_max) if default_max and float(default_max) > 0 else 20.0
    totals = []
    for i in range(count):
        if i < len(parsed):
            try:
                val = float(parsed[i])
                totals.append(val if val > 0 else fallback)
                continue
            except (TypeError, ValueError):
                pass
        totals.append(fallback)
    return totals


def _decorate_component(comp: dict) -> dict:
    count = max(1, int(comp.get("item_count") or 1))
    weight = float(comp.get("weight") or 0.0)
    default_max = float(comp.get("default_max_score") or 20.0)
    if default_max <= 0:
        default_max = 20.0
    totals = _normalize_item_totals(count, default_max, comp.get("item_totals"))
    decorated = dict(comp)
    decorated["item_count"] = count
    decorated["weight"] = weight
    decorated["default_max_score"] = default_max
    decorated["item_totals"] = totals
    decorated["weight_display"] = format_num(weight)
    decorated["default_max_display"] = format_num(default_max)
    decorated["item_totals_display"] = [format_num(t) for t in totals]
    decorated["per_item_weight"] = format_num(weight / count)
    return decorated


def get_class_components(conn, class_id):
    if not class_id:
        return [_decorate_component(c) for c in DEFAULT_COMPONENTS]

    rows = conn.execute(
        """
        SELECT id, name, weight, item_count, default_max_score, item_max_scores
        FROM grading_components
        WHERE class_id = ?
        ORDER BY sort_order ASC, id ASC
        """,
        (class_id,),
    ).fetchall()

    if rows:
        return [
            _decorate_component({
                "id": r["id"],
                "name": r["name"],
                "weight": r["weight"],
                "item_count": r["item_count"],
                "default_max_score": r["default_max_score"],
                "item_totals": r["item_max_scores"],
            })
            for r in rows
        ]

    for idx, comp in enumerate(DEFAULT_COMPONENTS):
        conn.execute(
            """
            INSERT INTO grading_components
                (class_id, name, weight, item_count, default_max_score, item_max_scores, sort_order)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                class_id,
                comp["name"],
                comp["weight"],
                comp["item_count"],
                comp["default_max_score"],
                json.dumps(comp["item_totals"]),
                idx,
            ),
        )
    conn.commit()
    return get_class_components(conn, class_id)


def expand_component_columns(components):
    """Expand each category into individual graded items with their own total score."""
    expanded = []
    for comp in components:
        count = max(1, int(comp.get("item_count") or 1))
        weight = float(comp.get("weight") or 0.0)
        totals = comp.get("item_totals") or [float(comp.get("default_max_score") or 20.0)] * count

        for idx in range(1, count + 1):
            label = f"{comp['name']} #{idx}" if count > 1 else comp["name"]
            storage_key = f"{comp['name']}::{idx}" if count > 1 else comp["name"]
            max_score = float(totals[idx - 1]) if idx - 1 < len(totals) else 20.0
            if max_score <= 0:
                max_score = 20.0

            expanded.append({
                "category": comp["name"],
                "item_index": idx,
                "item_count": count,
                "label": label,
                "storage_key": storage_key,
                "category_weight": weight,
                "max_score": max_score,
                "max_score_display": format_num(max_score),
            })
    return expanded


def convert_to_college_grade(percentage_score: float) -> float:
    """Convert a 0-100 weighted percentage score to the 1.00-5.00 college scale."""
    pct = max(0.0, min(100.0, float(percentage_score or 0.0)))
    thresholds = [
        (97.0, 1.00),
        (94.0, 1.25),
        (91.0, 1.50),
        (88.0, 1.75),
        (85.0, 2.00),
        (82.0, 2.25),
        (79.0, 2.50),
        (76.0, 2.75),
        (75.0, 3.00),
    ]
    for cutoff, grade in thresholds:
        if pct >= cutoff:
            return grade
    return 5.00


def insert_message(conn, sender, initials, subject, body):
    conn.execute(
        """
        INSERT INTO messages (sender, initials, subject, body, time, unread, archived)
        VALUES (?, ?, ?, ?, ?, 1, 0)
        """,
        (sender, initials, subject, body, datetime.now().strftime("%I:%M %p")),
    )


def get_logged_in_user(conn):
    user_id = session.get("user_id")
    if user_id:
        row = conn.execute(
            "SELECT * FROM users WHERE id = ?",
            (user_id,),
        ).fetchone()
        if row:
            data = dict(row)
            name_source = data.get("full_name") or data.get("username") or "User"
            data["initials"] = _compute_initials(name_source, "U")
            data["notifications"] = {
                "announcements": bool(data.get("notif_announcements", 1)),
                "attendance": bool(data.get("notif_attendance", 1)),
                "system": bool(data.get("notif_system", 1)),
            }
            data["preferences"] = {
                "theme_mode": data.get("theme_mode") or "Light Mode",
                "theme_color": _normalize_palette(data.get("theme_color")),
                "language": data.get("language") or "English",
            }
            return data

    row = conn.execute("SELECT * FROM user_account WHERE id = 1").fetchone()
    if row:
        data = dict(row)
        name_source = data.get("full_name") or data.get("username") or "Teacher"
        data["initials"] = _compute_initials(name_source, "T")
        data["notifications"] = {
            "announcements": bool(data.get("notif_announcements", 1)),
            "attendance": bool(data.get("notif_attendance", 1)),
            "system": bool(data.get("notif_system", 1)),
        }
        data["preferences"] = {
            "theme_mode": data.get("theme_mode") or "Light Mode",
            "theme_color": _normalize_palette(data.get("theme_color")),
            "language": data.get("language") or "English",
        }
        return data

    return {
        "username": "admin",
        "full_name": "Teacher Admin",
        "email": "teacher@ams.edu.ph",
        "role": "Administrator",
        "initials": "TA",
        "notifications": {"announcements": True, "attendance": True, "system": True},
        "preferences": {"theme_mode": "Light Mode", "theme_color": "rose", "language": "English"},
    }


def _resolve_selected_class(all_classes: list[dict], class_id: int | None) -> dict | None:
    if not all_classes:
        return None
    if class_id:
        return next((c for c in all_classes if c["id"] == class_id), all_classes[0])
    return all_classes[0]


# ==========================================
# NAME PARSING, OCR & ROSTER IMPORT HELPERS
# ==========================================

def format_student_id(index_one_based: int, school_year: str) -> str:
    clean_year = re.sub(r"\D", "", school_year or "") or str(datetime.now().year)
    return f"{clean_year} - {index_one_based:03d}"


def _slug_email_part(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text or "")
    normalized = normalized.replace("ñ", "n").replace("Ñ", "N")
    ascii_only = normalized.encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^A-Za-z]+", "", ascii_only).lower()


def generate_student_email(full_name: str) -> str:
    clean = (full_name or "").strip()
    if "," in clean:
        surname_raw, given_raw = clean.split(",", 1)
        given_tokens = [t for t in re.split(r"\s+", given_raw.strip()) if t]
        first_name = given_tokens[0] if given_tokens else "student"
        surname = surname_raw.strip()
    else:
        tokens = [t for t in re.split(r"\s+", clean) if t]
        first_name = tokens[0] if tokens else "student"
        surname = tokens[-1] if len(tokens) > 1 else "user"

    name_slug = _slug_email_part(first_name) or "student"
    surname_slug = _slug_email_part(surname) or "user"
    return f"{name_slug}.{surname_slug}@asm.edu.ph"


def extract_school_year(student_no: str, fallback_year: str = "2026") -> str:
    if student_no:
        match = re.search(r"\b(19|20)\d{2}\b", student_no)
        if match:
            return match.group(0)
    clean_fallback = re.sub(r"\D", "", fallback_year or "")
    return clean_fallback or str(datetime.now().year)


def _capitalize_name_part(value: str) -> str:
    value = re.sub(r"\s+", " ", (value or "").strip().lower())
    return re.sub(
        r"(^|[\s\-'’])([a-zñáéíóú])",
        lambda match: match.group(1) + match.group(2).upper(),
        value,
    )


def normalize_surname_first_name(raw_text: str) -> str | None:
    if not raw_text:
        return None

    text = str(raw_text).strip()
    if not text or "@" in text or "http://" in text.lower() or "https://" in text.lower():
        return None

    text = re.sub(r"^\s*\d{1,3}[\).\-\s]+", "", text)
    text = re.sub(r"\s*,\s*", ", ", text)
    text = re.sub(r"\s+", " ", text).strip(" -|:\t;")
    if not text or re.search(r"\d", text):
        return None
    if not re.fullmatch(r"[A-Za-zÑñÁÉÍÓÚáéíóú,.\-\'’\s]+", text):
        return None

    tokens = re.findall(r"[A-Za-zÑñÁÉÍÓÚáéíóú.\-\'’]+", text)
    cleaned_tokens = [token.strip(".") for token in tokens if token.strip(".")]
    if len(cleaned_tokens) < 2:
        return None

    lower_words = [re.sub(r"[^a-zñ]", "", token.lower()) for token in cleaned_tokens]
    lower_words = [word for word in lower_words if word]
    if not lower_words or all(word in NON_NAME_WORDS for word in lower_words):
        return None
    if sum(len(word) for word in lower_words) < 3:
        return None

    if "," in text:
        surname_raw, given_raw = text.split(",", 1)
        surname = _capitalize_name_part(surname_raw)
        given_names = _capitalize_name_part(given_raw)
    else:
        name_tokens = text.split()
        surname_start = len(name_tokens) - 1
        if len(name_tokens) >= 3 and name_tokens[-3].lower() == "de" and name_tokens[-2].lower() == "la":
            surname_start = len(name_tokens) - 3
        elif len(name_tokens) >= 2 and name_tokens[-2].lower() in {
            "de", "del", "dela", "la", "las", "los", "san", "santa", "van", "von", "bin", "al"
        }:
            surname_start = len(name_tokens) - 2
        surname = _capitalize_name_part(" ".join(name_tokens[surname_start:]))
        given_names = _capitalize_name_part(" ".join(name_tokens[:surname_start]))

    if not surname or not given_names:
        return None
    return f"{surname}, {given_names}"


def reindex_class_students_alphabetically(conn, class_id: int, default_school_year: str = "2026"):
    rows = conn.execute(
        """
        SELECT id, student_no, name, email
        FROM enrolled_students
        WHERE class_id = ?
        ORDER BY LOWER(TRIM(name)) ASC, id ASC
        """,
        (class_id,),
    ).fetchall()

    for idx, row in enumerate(rows, start=1):
        school_year = extract_school_year(row["student_no"], default_school_year)
        new_student_no = format_student_id(idx, school_year)
        conn.execute(
            "UPDATE enrolled_students SET student_no = ? WHERE id = ?",
            (new_student_no, row["id"]),
        )
    conn.commit()


def _canonical_header(value: str) -> str:
    value = re.sub(r"[^a-z0-9 ]", " ", str(value or "").lower())
    return re.sub(r"\s+", " ", value).strip()


def _extract_records_from_rows(rows):
    names, seen = [], set()
    detected_sections = []
    rows = [list(row) for row in rows if row is not None]
    name_col = section_col = None
    header_row_index = None

    for ridx, row in enumerate(rows[:25]):
        headers = [_canonical_header(v) for v in row]
        nidx = next((i for i, h in enumerate(headers) if h in NAME_HEADERS), None)
        sidx = next((i for i, h in enumerate(headers) if h in SECTION_HEADERS), None)
        if nidx is not None:
            name_col, section_col, header_row_index = nidx, sidx, ridx
            break

    data_rows = rows[header_row_index + 1:] if header_row_index is not None else rows
    for row in data_rows:
        if not row:
            continue
        candidate = None
        if name_col is not None and name_col < len(row):
            candidate = normalize_surname_first_name(str(row[name_col] or ""))
        else:
            for cell in row:
                candidate = normalize_surname_first_name(str(cell or ""))
                if candidate:
                    break
        if candidate:
            key = re.sub(r"[^a-zñ]", "", candidate.lower())
            if key and key not in seen:
                seen.add(key)
                names.append(candidate)
        if section_col is not None and section_col < len(row):
            section_value = str(row[section_col] or "").strip()
            if section_value and len(section_value) < 80 and not normalize_surname_first_name(section_value):
                detected_sections.append(section_value)

    detected_section = Counter(detected_sections).most_common(1)[0][0] if detected_sections else None
    return names, detected_section


def _extract_names_from_lines(lines: list[str]) -> list[str]:
    rows = []
    for line in lines:
        clean = str(line or "").strip().strip("|[]{}:; \t")
        if clean:
            rows.append(re.split(r"\t+|\s{2,}|\s*\|\s*", clean))
    names, _ = _extract_records_from_rows(rows)
    if names:
        return names

    names, seen = [], set()
    for line in lines:
        candidate = normalize_surname_first_name(str(line or ""))
        if candidate:
            key = re.sub(r"[^a-zñ]", "", candidate.lower())
            if key and key not in seen:
                seen.add(key)
                names.append(candidate)
    return names


def parse_names_from_text(raw_text: str) -> list[str]:
    rows = list(csv.reader(io.StringIO(raw_text)))
    names, _ = _extract_records_from_rows(rows)
    return names or _extract_names_from_lines(raw_text.splitlines())


def _detect_section_in_text(text: str):
    patterns = [
        r"\b[A-Z]{2,}(?:-[A-Z0-9]+){1,5}\b",
        r"\b(?:GRADE|GR)\s*\d{1,2}\s*[- ]\s*[A-Z][A-Z0-9 -]{1,20}",
        r"\b(?:SECTION|SEC\.?|YEAR & SECTION|YEAR AND SECTION)\s*[:\-]?\s*([A-Z0-9][A-Z0-9 -]{1,24})",
    ]
    upper = (text or "").upper()
    for pattern in patterns:
        matches = re.findall(pattern, upper)
        if matches:
            value = matches[0]
            if isinstance(value, tuple):
                value = value[0]
            value = re.sub(r"\s+", " ", str(value)).strip(" -:")
            if value and value not in {"STUDENT NAME", "SECTION"}:
                return value
    return None


def _ocr_words(image):
    scale = max(2, min(3, 2200 // max(image.width, 1)))
    resampling = getattr(Image, "Resampling", Image).LANCZOS
    enlarged = image.resize((image.width * scale, image.height * scale), resampling)
    data = pytesseract.image_to_data(
        enlarged,
        config="--oem 3 --psm 6 -c preserve_interword_spaces=1",
        lang="eng",
        output_type=pytesseract.Output.DICT,
    )
    words = []
    for idx, raw in enumerate(data.get("text", [])):
        token = str(raw or "").strip()
        try:
            confidence = float(data["conf"][idx])
        except (TypeError, ValueError, KeyError):
            confidence = -1
        if not token or confidence < 12:
            continue
        words.append({
            "text": token,
            "x": data["left"][idx] / scale,
            "y": data["top"][idx] / scale,
            "w": data["width"][idx] / scale,
            "h": data["height"][idx] / scale,
            "cy": (data["top"][idx] + data["height"][idx] / 2) / scale,
            "conf": confidence,
        })
    return words


def _section_from_ocr_words(words, section_left):
    candidates = []
    for word in words:
        if word["x"] < section_left or word["cy"] < 90:
            continue
        token = re.sub(r"[^A-Z0-9-]", "", word["text"].upper())
        if re.fullmatch(r"[A-Z]{2,}(?:-[A-Z0-9]{1,}){1,5}", token):
            token = re.sub(r"-(2)[48](-M)$", r"-\1A\2", token)
            candidates.append(token)
    if not candidates:
        return None
    return Counter(candidates).most_common(1)[0][0]


def _extract_roster_from_image(image):
    words = _ocr_words(image)
    if not words:
        return [], None

    header_words = [w for w in words if w["cy"] < image.height * 0.30]
    student_no = [w for w in header_words if w["text"].lower().strip(".:#") in {"no", "no."}]
    name_header = [w for w in header_words if w["text"].lower().strip(".:#") == "name"]
    section_header = [w for w in header_words if w["text"].lower().strip(".:#") == "section"]

    rough_section_tokens = [
        w for w in words
        if w["x"] > image.width * 0.70
        and re.fullmatch(r"[A-Za-z]{2,}(?:-[A-Za-z0-9]{1,}){1,5}", w["text"].strip("|/:;"))
    ]
    table_layout_found = bool(name_header and section_header) or len(rough_section_tokens) >= 2
    if name_header and section_header:
        name_center = sum(w["x"] + w["w"] / 2 for w in name_header) / len(name_header)
        section_center = sum(w["x"] + w["w"] / 2 for w in section_header) / len(section_header)
        if student_no:
            student_no_center = sum(w["x"] + w["w"] / 2 for w in student_no) / len(student_no)
            name_left = student_no_center + 0.15 * (name_center - student_no_center)
        else:
            name_left = max(0, name_center - image.width * 0.30)
        section_left = name_center + 0.70 * (section_center - name_center)
        header_y = max(w["cy"] for w in name_header + section_header)
    elif table_layout_found:
        name_left, section_left = image.width * 0.17, image.width * 0.76
        header_y = image.height * 0.12
    else:
        name_left, section_left = image.width * 0.02, image.width * 0.98
        header_y = image.height * 0.08

    row_words = [w for w in words if name_left <= w["x"] < section_left and w["cy"] > header_y + 4]

    grouped = []
    for word in sorted(row_words, key=lambda w: (w["cy"], w["x"])):
        if not grouped or word["cy"] - grouped[-1]["center"] > max(6, image.height * 0.009):
            grouped.append({"center": word["cy"], "words": [word]})
        else:
            grouped[-1]["words"].append(word)
            grouped[-1]["center"] = sum(w["cy"] for w in grouped[-1]["words"]) / len(grouped[-1]["words"])

    names, seen = [], set()
    for group in grouped:
        ordered = sorted(group["words"], key=lambda w: w["x"])
        cleaned_tokens = [re.sub(r"^[^A-Za-zÑñ]+", "", w["text"]) for w in ordered]
        row_text = " ".join(token for token in cleaned_tokens if token)
        row_text = re.sub(r"^[\s|/:;]+", "", row_text)
        row_text = re.sub(r"[|]+", " ", row_text)
        candidate = normalize_surname_first_name(row_text)
        if candidate:
            key = re.sub(r"[^a-zñ]", "", candidate.lower())
            if key and key not in seen:
                seen.add(key)
                names.append(candidate)

    detected_section = _section_from_ocr_words(words, section_left) if table_layout_found else None
    if not detected_section:
        detected_section = _detect_section_in_text(" ".join(w["text"] for w in words))
    return names, detected_section


def extract_names_from_upload(file_storage) -> tuple[list[str], str | None, str | None]:
    filename = secure_filename(file_storage.filename or "")
    ext = os.path.splitext(filename)[1].lower()
    detected_section = None

    try:
        if ext in TEXT_EXTENSIONS:
            raw_text = file_storage.read().decode("utf-8-sig", errors="replace")
            names = parse_names_from_text(raw_text)
            return names, _detect_section_in_text(raw_text), None

        if ext in EXCEL_EXTENSIONS:
            if not XLSX_AVAILABLE:
                return [], None, "Excel reading requires openpyxl. Install it with: pip install openpyxl"
            wb = openpyxl.load_workbook(file_storage.stream, data_only=True, read_only=True)
            all_names, sections = [], []
            for sheet in wb.worksheets:
                rows = list(sheet.iter_rows(values_only=True))
                names, section = _extract_records_from_rows(rows)
                all_names.extend(names)
                if section:
                    sections.append(section)
            wb.close()
            if sections:
                detected_section = Counter(sections).most_common(1)[0][0]
            return list(dict.fromkeys(all_names)), detected_section, None

        if ext in LEGACY_EXCEL_EXTENSIONS:
            try:
                import xlrd
            except ImportError:
                return [], None, "Legacy .xls files require xlrd. Install it with: pip install xlrd"
            book = xlrd.open_workbook(file_contents=file_storage.read())
            all_names, sections = [], []
            for sheet in book.sheets():
                rows = [[sheet.cell_value(r, c) for c in range(sheet.ncols)] for r in range(sheet.nrows)]
                names, section = _extract_records_from_rows(rows)
                all_names.extend(names)
                if section:
                    sections.append(section)
            if sections:
                detected_section = Counter(sections).most_common(1)[0][0]
            return list(dict.fromkeys(all_names)), detected_section, None

        if ext in DOCX_EXTENSIONS:
            if not DOCX_AVAILABLE:
                return [], None, "Word .docx reading requires python-docx. Install it with: pip install python-docx"
            document = docx.Document(file_storage.stream)
            rows = [
                [cell.text.strip() for cell in row.cells]
                for table in document.tables
                for row in table.rows
            ]
            names, section = _extract_records_from_rows(rows)
            if not names:
                names = _extract_names_from_lines([para.text for para in document.paragraphs])
            section_fallback = _detect_section_in_text(" ".join(p.text for p in document.paragraphs))
            return names, section or section_fallback, None

        if ext in LEGACY_WORD_EXTENSIONS:
            converter = shutil.which("antiword")
            if not converter:
                return [], None, "Legacy .doc files require Antiword installed and available on PATH, or save the document as .docx."
            with tempfile.NamedTemporaryFile(suffix=".doc") as tmp:
                tmp.write(file_storage.read())
                tmp.flush()
                result = subprocess.run([converter, tmp.name], capture_output=True, text=True, timeout=30, check=False)
            if result.returncode != 0 or not result.stdout.strip():
                return [], None, "Could not extract text from this .doc file. Try saving it as .docx."
            raw_text = result.stdout
            return _extract_names_from_lines(raw_text.splitlines()), _detect_section_in_text(raw_text), None

        if ext in PDF_EXTENSIONS:
            if not PDF_AVAILABLE:
                return [], None, "PDF reading requires pypdf. Install it with: pip install pypdf"
            reader = PdfReader(file_storage.stream)
            all_text, all_names, sections = [], [], []
            for page in reader.pages:
                page_text = page.extract_text() or ""
                all_text.append(page_text)
                all_names.extend(_extract_names_from_lines(page_text.splitlines()))
                section = _detect_section_in_text(page_text)
                if section:
                    sections.append(section)
            combined_text = "\n".join(all_text)
            if not all_names:
                try:
                    from pdf2image import convert_from_bytes

                    if not OCR_AVAILABLE:
                        return [], None, "This PDF appears to be scanned. Install Pillow, pytesseract, pdf2image, and the Tesseract/Poppler applications to read scanned PDFs."
                    file_storage.stream.seek(0)
                    pages = convert_from_bytes(file_storage.read(), dpi=250)
                    ocr_text = "\n".join(
                        pytesseract.image_to_string(page, config="--oem 3 --psm 6", lang="eng")
                        for page in pages
                    )
                    all_names = _extract_names_from_lines(ocr_text.splitlines())
                    combined_text += "\n" + ocr_text
                    section = _detect_section_in_text(ocr_text)
                    if section:
                        sections.append(section)
                except ImportError:
                    return [], None, "Scanned PDF support requires pdf2image. Install it with: pip install pdf2image, plus Poppler and Tesseract on Windows."
            if sections:
                detected_section = Counter(sections).most_common(1)[0][0]
            return list(dict.fromkeys(all_names)), detected_section or _detect_section_in_text(combined_text), None

        if ext in IMAGE_EXTENSIONS:
            if not OCR_AVAILABLE:
                return [], None, "Photo OCR requires Pillow, pytesseract, and the Tesseract OCR application."
            image = Image.open(file_storage.stream).convert("RGB")
            names, detected_section = _extract_roster_from_image(image)
            if not names:
                return [], detected_section, (
                    "No student names could be confidently read. Please upload a clearer image "
                    "or use the preview/manual-entry option. No records were imported."
                )
            return names, detected_section, None

        return [], None, "Unsupported file type. Supported: .csv, .txt, .xlsx, .xlsm, .xls, .docx, .doc, .pdf, .png, .jpg, .jpeg, .webp."
    except Exception as exc:
        return [], None, f"Could not read this file ({ext or 'unknown format'}): {exc}"


def calculate_student_performance(conn, class_row, student_id):
    """Compute college grade (1.00-5.00) using (raw_score / item_max_score) * (category_weight / item_count)."""
    components = get_class_components(conn, class_row["id"])
    if not components:
        return {"status": "PENDING", "final_grade": None, "scale": "college"}

    expanded_items = expand_component_columns(components)
    scores = conn.execute(
        "SELECT component_name, score FROM student_grades WHERE student_id = ?",
        (student_id,),
    ).fetchall()
    score_map = {row["component_name"]: float(row["score"]) for row in scores}

    if not expanded_items or any(item["storage_key"] not in score_map for item in expanded_items):
        return {"status": "PENDING", "final_grade": None, "scale": "college"}

    total_weight = sum(float(c["weight"] or 0) for c in components)
    if round(total_weight, 5) != 100.0:
        return {"status": "FAILED", "final_grade": None, "scale": "college"}

    weighted_percent = 0.0
    for item in expanded_items:
        raw_score = score_map[item["storage_key"]]
        max_score = item["max_score"] if item["max_score"] > 0 else 20.0
        ratio = min(1.0, max(0.0, raw_score / max_score))
        exact_item_weight = item["category_weight"] / item["item_count"]
        weighted_percent += ratio * exact_item_weight

    college_grade = convert_to_college_grade(weighted_percent)
    passed = 1.00 <= college_grade <= 3.00
    return {
        "status": "PASSED" if passed else "FAILED",
        "final_grade": round(college_grade, 5),
        "scale": "college",
    }


# ==========================================
# CONTEXT PROCESSOR
# ==========================================

@app.context_processor
def inject_current_user():
    if not session.get("logged_in"):
        return {"user": None, "current_user": None}
    conn = get_db()
    user = get_logged_in_user(conn)
    conn.close()
    return {"user": user, "current_user": user}


# ==========================================
# 1. LOGIN, REGISTER & LOGOUT ROUTES
# ==========================================

@app.route("/", methods=["GET", "POST"])
@app.route("/login", methods=["GET", "POST"])
def login():
    mode = request.args.get("mode", "login")
    error = None
    notice = request.args.get("notice")

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        remember = request.form.get("remember") == "on"

        conn = get_db()
        user = conn.execute(
            "SELECT * FROM users WHERE LOWER(username) = LOWER(?)",
            (username,),
        ).fetchone()
        conn.close()

        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["logged_in"] = True
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session.permanent = remember
            return redirect(url_for("view_classes"))

        error = "Invalid username or password."
        mode = "login"

    return render_template("login.html", mode=mode, error=error, notice=notice, user=None)


@app.route("/register", methods=["POST"])
def register():
    full_name = (request.form.get("full_name") or "").strip()
    email = (request.form.get("email") or "").strip()
    username = (request.form.get("username") or "").strip()
    password = request.form.get("password") or ""
    confirm_password = request.form.get("confirm_password") or ""

    if not username or not password:
        return render_template(
            "login.html",
            mode="register",
            error="Username and password are required.",
            user=None,
        )

    if len(password) < 6:
        return render_template(
            "login.html",
            mode="register",
            error="Password must be at least 6 characters long.",
            user=None,
        )

    if password != confirm_password:
        return render_template(
            "login.html",
            mode="register",
            error="Passwords do not match.",
            user=None,
        )

    conn = get_db()
    existing = conn.execute(
        "SELECT id FROM users WHERE LOWER(username) = LOWER(?)",
        (username,),
    ).fetchone()

    if existing:
        conn.close()
        return render_template(
            "login.html",
            mode="register",
            error="That username is already taken.",
            user=None,
        )

    conn.execute(
        """
        INSERT INTO users (username, password_hash, full_name, email, role)
        VALUES (?, ?, ?, ?, ?)
        """,
        (
            username,
            generate_password_hash(password),
            full_name or username,
            email,
            "Instructor",
        ),
    )
    conn.commit()
    conn.close()

    return redirect(
        url_for(
            "login",
            mode="login",
            notice="Account created! You can now log in with your new credentials.",
        )
    )


@app.route("/logout")
@login_required
def logout():
    session.clear()
    return redirect(url_for("login"))


# ==========================================
# 2. CLASSES ROUTES
# ==========================================

@app.route("/classes")
@login_required
def view_classes():
    conn = get_db()
    sync_student_counts(conn)

    search_query = request.args.get("search", "").strip()
    shift_filter = request.args.get("shift", "all")
    show_modal = request.args.get("modal") == "add"

    query = "SELECT * FROM classes WHERE 1=1"
    params = []

    if shift_filter != "all":
        query += " AND LOWER(shift) = LOWER(?)"
        params.append(shift_filter)

    if search_query:
        q = f"%{search_query.lower()}%"
        query += " AND (LOWER(name) LIKE ? OR LOWER(code) LIKE ?)"
        params.extend([q, q])

    query += " ORDER BY id ASC"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "classes.html",
        classes=[dict(r) for r in rows],
        search_query=search_query,
        shift_filter=shift_filter,
        show_modal=show_modal,
    )


@app.route("/classes/add", methods=["POST"])
@login_required
def add_class():
    code = request.form.get("courseCode", "").strip()
    name = request.form.get("courseName", "").strip()
    shift = request.form.get("courseShift", "Morning")
    schedule = request.form.get("courseSchedule", "TBA").strip()
    room = request.form.get("courseRoom", "TBA").strip()
    initial_students = int(request.form.get("courseStudents", 0) or 0)

    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO classes (code, name, shift, section_label, schedule, room, students)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (code, name, shift, f"{shift} Section", schedule, room, initial_students),
    )
    new_id = cur.lastrowid

    for order_idx, comp in enumerate(DEFAULT_COMPONENTS):
        cur.execute(
            """
            INSERT INTO grading_components
                (class_id, name, weight, item_count, default_max_score, item_max_scores, sort_order)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                new_id,
                comp["name"],
                comp["weight"],
                comp["item_count"],
                comp["default_max_score"],
                json.dumps(comp["item_totals"]),
                order_idx,
            ),
        )

    conn.commit()
    conn.close()
    return redirect(url_for("view_classes"))


@app.route("/classes/delete/<int:class_id>", methods=["POST"])
@login_required
def delete_class(class_id):
    conn = get_db()
    conn.execute("DELETE FROM classes WHERE id = ?", (class_id,))
    conn.commit()
    conn.close()
    return redirect(url_for("view_classes"))


# ==========================================
# 3. STUDENTS ROUTES
# ==========================================

@app.route("/students")
@login_required
def view_students():
    class_id = request.args.get("class_id", type=int)
    search_query = request.args.get("search", "").strip()
    modal_param = request.args.get("modal", "")
    show_modal = modal_param if modal_param in {"enroll", "import"} else None
    edit_student_id = request.args.get("edit_student", type=int)
    edit_student = None
    notice = request.args.get("notice")
    notice_type = request.args.get("notice_type", "info")

    conn = get_db()
    all_classes = [dict(r) for r in conn.execute("SELECT * FROM classes ORDER BY id ASC").fetchall()]
    selected_class = _resolve_selected_class(all_classes, class_id)

    roster = []
    if selected_class:
        existing_name_rows = conn.execute(
            "SELECT id, name FROM enrolled_students WHERE class_id = ?",
            (selected_class["id"],),
        ).fetchall()
        for name_row in existing_name_rows:
            formatted_name = normalize_surname_first_name(name_row["name"])
            if formatted_name and formatted_name != name_row["name"]:
                conn.execute(
                    "UPDATE enrolled_students SET name = ? WHERE id = ?",
                    (formatted_name, name_row["id"]),
                )
        conn.commit()
        reindex_class_students_alphabetically(conn, selected_class["id"])
        sync_student_counts(conn)

        query = "SELECT * FROM enrolled_students WHERE class_id = ?"
        params = [selected_class["id"]]
        if search_query:
            q = f"%{search_query.lower()}%"
            query += " AND (LOWER(name) LIKE ? OR LOWER(student_no) LIKE ? OR LOWER(email) LIKE ?)"
            params.extend([q, q, q])
        query += " ORDER BY LOWER(TRIM(name)) ASC, id ASC"
        roster = [dict(r) for r in conn.execute(query, params).fetchall()]
        class_row = conn.execute("SELECT * FROM classes WHERE id = ?", (selected_class["id"],)).fetchone()
        for student in roster:
            student.update(calculate_student_performance(conn, class_row, student["id"]))

        if edit_student_id:
            edit_row = conn.execute(
                "SELECT * FROM enrolled_students WHERE id = ? AND class_id = ?",
                (edit_student_id, selected_class["id"]),
            ).fetchone()
            if edit_row:
                edit_student = dict(edit_row)

    conn.close()

    return render_template(
        "student.html",
        all_classes=all_classes,
        selected_class=selected_class,
        students=roster,
        search_query=search_query,
        show_modal=show_modal,
        edit_student=edit_student,
        notice=notice,
        notice_type=notice_type,
    )


@app.route("/students/enroll/<int:class_id>", methods=["POST"])
@login_required
def enroll_student(class_id):
    school_year = request.form.get("schoolYear", "2026").strip()
    year_section = request.form.get("yearSection", "").strip()
    raw_name = request.form.get("studentName", "").strip()

    normalized_name = normalize_surname_first_name(raw_name)
    if not normalized_name:
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                notice="Enter a valid student name (e.g., SURNAME, NAME, MIDDLE or First Middle Last).",
                notice_type="error",
            )
        )

    generated_email = generate_student_email(normalized_name)

    conn = get_db()
    duplicate = conn.execute(
        "SELECT id FROM enrolled_students WHERE class_id = ? AND LOWER(name) = LOWER(?)",
        (class_id, normalized_name),
    ).fetchone()
    if duplicate:
        conn.close()
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                notice="This student is already enrolled in this class.",
                notice_type="error",
            )
        )

    conn.execute(
        """
        INSERT INTO enrolled_students (class_id, student_no, name, email, year_section)
        VALUES (?, ?, ?, ?, ?)
        """,
        (class_id, format_student_id(1, school_year), normalized_name, generated_email, year_section),
    )
    reindex_class_students_alphabetically(conn, class_id, default_school_year=school_year)
    sync_student_counts(conn)
    conn.close()

    return redirect(
        url_for(
            "view_students",
            class_id=class_id,
            notice=f"Enrolled '{normalized_name}' ({generated_email}) in alphabetical order.",
        )
    )


@app.route("/students/import/<int:class_id>", methods=["POST"])
@login_required
def import_students_file(class_id):
    uploaded_file = request.files.get("studentFile")
    school_year = request.form.get("schoolYear", "2026").strip()
    year_section = request.form.get("yearSection", "").strip()

    if not uploaded_file or not uploaded_file.filename:
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                notice="Please choose a file or photo to upload.",
                notice_type="error",
            )
        )

    names, detected_section, error_msg = extract_names_from_upload(uploaded_file)
    if error_msg:
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                notice=error_msg,
                notice_type="error",
            )
        )

    if not names:
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                notice="No valid student names were found in the uploaded file.",
                notice_type="error",
            )
        )

    conn = get_db()
    class_row = conn.execute("SELECT section_label, code FROM classes WHERE id = ?", (class_id,)).fetchone()
    if not class_row:
        conn.close()
        return redirect(url_for("view_students", notice="The selected class could not be found.", notice_type="error"))

    final_year_section = detected_section or year_section or class_row["section_label"] or class_row["code"]

    existing = {
        re.sub(r"[^a-zñ]", "", row["name"].lower())
        for row in conn.execute("SELECT name FROM enrolled_students WHERE class_id = ?", (class_id,)).fetchall()
    }
    imported_count = 0
    duplicate_count = 0
    for student_name in names:
        key = re.sub(r"[^a-zñ]", "", student_name.lower())
        if not key or key in existing:
            duplicate_count += 1
            continue
        conn.execute(
            """
            INSERT INTO enrolled_students (class_id, student_no, name, email, year_section)
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                class_id,
                format_student_id(1, school_year),
                student_name,
                generate_student_email(student_name),
                final_year_section,
            ),
        )
        existing.add(key)
        imported_count += 1

    reindex_class_students_alphabetically(conn, class_id, default_school_year=school_year)
    sync_student_counts(conn)
    conn.close()

    return redirect(
        url_for(
            "view_students",
            class_id=class_id,
            notice=f"Imported {imported_count} student(s). Skipped {duplicate_count} duplicate(s). Section: {final_year_section}.",
        )
    )


@app.route("/students/edit/<int:class_id>/<int:student_id>", methods=["POST"])
@login_required
def edit_student(class_id, student_id):
    raw_name = request.form.get("studentName", "").strip()
    email = request.form.get("studentEmail", "").strip()
    year_section = request.form.get("yearSection", "").strip()

    normalized_name = normalize_surname_first_name(raw_name)
    if not normalized_name:
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                edit_student=student_id,
                notice="Please enter a valid full student name.",
                notice_type="error",
            )
        )

    if email and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email):
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                edit_student=student_id,
                notice="Please enter a valid email address.",
                notice_type="error",
            )
        )

    conn = get_db()
    current = conn.execute(
        "SELECT id FROM enrolled_students WHERE id = ? AND class_id = ?",
        (student_id, class_id),
    ).fetchone()
    if not current:
        conn.close()
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                notice="Student record was not found in this class.",
                notice_type="error",
            )
        )

    duplicate = conn.execute(
        """
        SELECT id FROM enrolled_students
        WHERE class_id = ? AND LOWER(name) = LOWER(?) AND id != ?
        """,
        (class_id, normalized_name, student_id),
    ).fetchone()
    if duplicate:
        conn.close()
        return redirect(
            url_for(
                "view_students",
                class_id=class_id,
                edit_student=student_id,
                notice="Another student in this class already has that name.",
                notice_type="error",
            )
        )

    saved_email = email or generate_student_email(normalized_name)
    conn.execute(
        """
        UPDATE enrolled_students
        SET name = ?, email = ?, year_section = ?
        WHERE id = ? AND class_id = ?
        """,
        (normalized_name, saved_email, year_section, student_id, class_id),
    )
    reindex_class_students_alphabetically(conn, class_id)
    sync_student_counts(conn)
    conn.commit()
    conn.close()

    return redirect(
        url_for(
            "view_students",
            class_id=class_id,
            notice=f"Updated the student record for {normalized_name}. Grade records were preserved.",
        )
    )


@app.route("/students/remove/<int:class_id>/<int:student_id>", methods=["POST"])
@login_required
def remove_student(class_id, student_id):
    conn = get_db()
    conn.execute(
        "DELETE FROM enrolled_students WHERE id = ? AND class_id = ?",
        (student_id, class_id),
    )
    reindex_class_students_alphabetically(conn, class_id)
    sync_student_counts(conn)
    conn.close()

    return redirect(url_for("view_students", class_id=class_id))


# ==========================================
# 4. GRADEBOOK ROUTES
# ==========================================

@app.route("/gradebook")
@login_required
def view_gradebook():
    class_id = request.args.get("class_id", type=int)
    search = request.args.get("search", "").strip()
    notice = request.args.get("notice")
    notice_type = request.args.get("notice_type", "info")

    conn = get_db()
    all_classes = [dict(r) for r in conn.execute("SELECT * FROM classes ORDER BY id ASC").fetchall()]
    selected_class = _resolve_selected_class(all_classes, class_id)

    components = get_class_components(conn, selected_class["id"] if selected_class else None)
    expanded_items = expand_component_columns(components)
    total_weight = format_num(sum(float(c["weight"] or 0) for c in components))

    class_students = []
    if selected_class:
        reindex_class_students_alphabetically(conn, selected_class["id"])
        query = "SELECT * FROM enrolled_students WHERE class_id = ?"
        params = [selected_class["id"]]
        if search:
            q = f"%{search.lower()}%"
            query += " AND (LOWER(name) LIKE ? OR LOWER(student_no) LIKE ?)"
            params.extend([q, q])
        query += " ORDER BY LOWER(TRIM(name)) ASC, id ASC"
        class_students = [dict(r) for r in conn.execute(query, params).fetchall()]

    student_ids = [s["id"] for s in class_students]
    scores_by_student = {sid: {} for sid in student_ids}
    if student_ids:
        placeholders = ",".join("?" for _ in student_ids)
        grade_rows = conn.execute(
            f"SELECT student_id, component_name, score FROM student_grades WHERE student_id IN ({placeholders})",
            student_ids,
        ).fetchall()
        for gr in grade_rows:
            scores_by_student[gr["student_id"]][gr["component_name"]] = format_num(gr["score"])

    conn.close()

    student_records = []
    for student in class_students:
        s_id = student["id"]
        student_scores = scores_by_student.get(s_id, {})

        weighted_percent = 0.0
        completed_items = 0
        for item in expanded_items:
            key = item["storage_key"]
            if key in student_scores:
                completed_items += 1
                raw_score = float(student_scores[key])
                max_score = item["max_score"] if item["max_score"] > 0 else 20.0
                ratio = min(1.0, max(0.0, raw_score / max_score))
                exact_item_weight = item["category_weight"] / item["item_count"]
                weighted_percent += ratio * exact_item_weight

        college_grade = convert_to_college_grade(weighted_percent)
        is_complete = len(expanded_items) > 0 and completed_items == len(expanded_items)
        status = "PASSED" if (1.00 <= college_grade <= 3.00) else "FAILED"

        student_records.append({
            "id": student["id"],
            "student_no": student["student_no"],
            "name": student["name"],
            "email": student["email"],
            "year_section": student["year_section"],
            "scores": student_scores,
            "completed_items": completed_items,
            "total_items": len(expanded_items),
            "is_complete": is_complete,
            "status": status,
            "final_grade": f"{college_grade:.2f}",
            "final_grade_num": college_grade,
        })

    total_students = len(student_records)
    class_average = (
        f"{(sum(s['final_grade_num'] for s in student_records) / total_students):.2f}"
        if total_students > 0 else "0.00"
    )

    return render_template(
        "gradebook.html",
        all_classes=all_classes,
        selected_class=selected_class,
        grading_components=components,
        expanded_items=expanded_items,
        total_weight=total_weight,
        students=student_records,
        search=search,
        total_students=total_students,
        class_average=class_average,
        notice=notice,
        notice_type=notice_type,
    )


@app.route("/gradebook/grading-system/<int:class_id>", methods=["POST"])
@login_required
def save_grading_system(class_id):
    action = request.form.get("action", "save")
    names = request.form.getlist("component_name[]")
    weights = request.form.getlist("component_weight[]")
    item_counts = request.form.getlist("component_items[]")
    default_maxes = request.form.getlist("component_default_max[]")

    parsed_components = []
    for idx, (name, weight, count, default_max) in enumerate(
        zip(names, weights, item_counts, default_maxes)
    ):
        if action.startswith("remove_"):
            try:
                if idx == int(action.split("_", 1)[1]):
                    continue
            except ValueError:
                pass

        clean_name = (name or "").strip()
        try:
            clean_weight = round(float(weight or 0), 2)
        except ValueError:
            clean_weight = 0.0
        try:
            clean_count = max(1, min(30, int(count or 1)))
        except ValueError:
            clean_count = 1
        try:
            clean_default_max = float(default_max or 20)
            if clean_default_max <= 0:
                clean_default_max = 20.0
        except ValueError:
            clean_default_max = 20.0

        row_item_totals = []
        for item_idx in range(clean_count):
            field_val = request.form.get(f"item_max_{idx}_{item_idx}")
            try:
                val = float(field_val) if field_val not in (None, "") else clean_default_max
                row_item_totals.append(val if val > 0 else clean_default_max)
            except ValueError:
                row_item_totals.append(clean_default_max)

        if clean_name or action == "add_row":
            parsed_components.append({
                "name": clean_name or f"Component {len(parsed_components) + 1}",
                "weight": clean_weight,
                "item_count": clean_count,
                "default_max_score": clean_default_max,
                "item_totals": row_item_totals,
            })

    if action == "add_row":
        parsed_components.append({
            "name": f"Component {len(parsed_components) + 1}",
            "weight": 0.0,
            "item_count": 1,
            "default_max_score": 20.0,
            "item_totals": [20.0],
        })

    if not parsed_components:
        return redirect(
            url_for(
                "view_gradebook",
                class_id=class_id,
                notice="At least one grading component is required.",
                notice_type="error",
            )
        )

    seen_names = set()
    for comp in parsed_components:
        lower_name = comp["name"].lower()
        if lower_name in seen_names:
            return redirect(
                url_for(
                    "view_gradebook",
                    class_id=class_id,
                    notice=f"Duplicate component name '{comp['name']}'. Each component must be unique.",
                    notice_type="error",
                )
            )
        seen_names.add(lower_name)

    total_weight = round(sum(c["weight"] for c in parsed_components), 2)

    if action == "save":
        if any(c["weight"] <= 0 for c in parsed_components):
            return redirect(
                url_for(
                    "view_gradebook",
                    class_id=class_id,
                    notice="Every grading component must have a weight greater than 0%.",
                    notice_type="error",
                )
            )
        if total_weight > 100.0:
            return redirect(
                url_for(
                    "view_gradebook",
                    class_id=class_id,
                    notice=f"Total weight is {format_num(total_weight)}%. It must not exceed 100%.",
                    notice_type="error",
                )
            )
        if total_weight < 100.0:
            return redirect(
                url_for(
                    "view_gradebook",
                    class_id=class_id,
                    notice=f"Total weight is {format_num(total_weight)}%. Allocate the remaining {format_num(100.0 - total_weight)}% to reach 100%.",
                    notice_type="error",
                )
            )

    conn = get_db()
    conn.execute("DELETE FROM grading_components WHERE class_id = ?", (class_id,))
    for order_idx, comp in enumerate(parsed_components):
        conn.execute(
            """
            INSERT INTO grading_components
                (class_id, name, weight, item_count, default_max_score, item_max_scores, sort_order)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                class_id,
                comp["name"],
                comp["weight"],
                comp["item_count"],
                comp["default_max_score"],
                json.dumps(comp["item_totals"]),
                order_idx,
            ),
        )
    conn.commit()
    conn.close()

    if action == "add_row":
        msg, msg_type = "Added a new component row. Set its weight, items, and total score, then save.", "info"
    elif action.startswith("remove_"):
        msg, msg_type = "Component removed. Make sure your remaining weights total 100%.", "info"
    elif action == "apply_items":
        msg, msg_type = "Item counts and total scores updated.", "info"
    else:
        msg, msg_type = "Grading system saved! Total weight is 100% and college grades have been updated.", "success"

    return redirect(
        url_for(
            "view_gradebook",
            class_id=class_id,
            notice=msg,
            notice_type=msg_type,
        )
    )


@app.route("/gradebook/save-scores/<int:class_id>", methods=["POST"])
@login_required
def save_student_grades(class_id):
    conn = get_db()
    components = get_class_components(conn, class_id)
    expanded_items = expand_component_columns(components)
    item_map = {item["storage_key"]: item for item in expanded_items}

    for key, value in request.form.items():
        if not key.startswith("score__"):
            continue
        parts = key.split("__", 2)
        if len(parts) != 3:
            continue

        try:
            student_id = int(parts[1])
            storage_key = parts[2]
        except (ValueError, TypeError):
            continue

        if storage_key not in item_map:
            continue

        valid_student = conn.execute(
            "SELECT id FROM enrolled_students WHERE id = ? AND class_id = ?",
            (student_id, class_id),
        ).fetchone()
        if not valid_student:
            continue

        if value is None or str(value).strip() == "":
            conn.execute(
                "DELETE FROM student_grades WHERE student_id = ? AND component_name = ?",
                (student_id, storage_key),
            )
            continue

        try:
            numeric_score = float(value)
        except (ValueError, TypeError):
            continue

        max_allowed = item_map[storage_key]["max_score"]
        numeric_score = max(0.0, min(max_allowed, numeric_score))

        conn.execute(
            """
            INSERT INTO student_grades (student_id, component_name, score)
            VALUES (?, ?, ?)
            ON CONFLICT(student_id, component_name) DO UPDATE SET
                score = excluded.score
            """,
            (student_id, storage_key, numeric_score),
        )

    conn.commit()
    conn.close()

    return redirect(
        url_for(
            "view_gradebook",
            class_id=class_id,
            notice="Student scores saved and college grades recalculated.",
            notice_type="success",
        )
    )


# ==========================================
# 5. SCHEDULE ROUTES
# ==========================================

@app.route("/schedule")
@login_required
def view_schedule():
    selected_class_id = request.args.get("class_id", type=int)
    notice = request.args.get("notice")

    conn = get_db()
    classes = [dict(r) for r in conn.execute("SELECT * FROM classes ORDER BY id ASC").fetchall()]
    unread_count = get_unread_count(conn)
    conn.close()

    return render_template(
        "schedule.html",
        classes=classes,
        selected_class_id=selected_class_id,
        notice=notice,
        unread_count=unread_count,
    )


@app.route("/schedule/save", methods=["POST"])
@login_required
def save_schedule():
    class_id = request.form.get("class_id", type=int)
    days = request.form.getlist("days")
    start_time = format_time_12h(request.form.get("start_time", "08:00"))
    end_time = format_time_12h(request.form.get("end_time", "10:00"))
    room = request.form.get("room", "").strip()
    send_mail = request.form.get("send_mail") == "yes"

    days_str = " / ".join(days) if days else "TBA"
    formatted_sched = f"{days_str} {start_time} - {end_time}"

    conn = get_db()
    target_row = conn.execute("SELECT * FROM classes WHERE id = ?", (class_id,)).fetchone()

    if target_row:
        target_cls = dict(target_row)
        conn.execute(
            "UPDATE classes SET schedule = ?, room = ? WHERE id = ?",
            (formatted_sched, room, class_id),
        )
        if send_mail:
            insert_message(
                conn,
                "Schedule Alert",
                "SA",
                f"Schedule Updated: {target_cls['code']} - {target_cls['name']}",
                f"Class {target_cls['code']} ({target_cls['name']}) is now scheduled on {formatted_sched} at {room}.",
            )
        conn.commit()
        conn.close()
        return redirect(
            url_for(
                "view_schedule",
                class_id=class_id,
                notice=f"Schedule saved for {target_cls['code']} ({formatted_sched}).",
            )
        )

    conn.close()
    return redirect(url_for("view_schedule"))


@app.route("/schedule/notify/<int:class_id>", methods=["POST"])
@login_required
def notify_class_schedule(class_id):
    conn = get_db()
    target_row = conn.execute("SELECT * FROM classes WHERE id = ?", (class_id,)).fetchone()

    if target_row:
        target_cls = dict(target_row)
        insert_message(
            conn,
            "Schedule Reminder",
            "SR",
            f"Reminder: {target_cls['code']} Timetable",
            f"Reminder for {target_cls['name']}: Schedule is {target_cls['schedule']} in {target_cls['room']}.",
        )
        conn.commit()
        conn.close()
        return redirect(
            url_for(
                "view_schedule",
                notice=f"Notification sent to Messages for {target_cls['code']}.",
            )
        )

    conn.close()
    return redirect(url_for("view_schedule"))


# ==========================================
# 6. MESSAGES / MAIL ROUTES
# ==========================================

@app.route("/messages")
@login_required
def view_messages():
    current_tab = request.args.get("tab", "inbox")
    search_query = request.args.get("search", "").strip()

    conn = get_db()
    inbox_messages = [
        dict(r)
        for r in conn.execute("SELECT * FROM messages WHERE archived = 0 ORDER BY id DESC").fetchall()
    ]
    archived_messages = [
        dict(r)
        for r in conn.execute("SELECT * FROM messages WHERE archived = 1 ORDER BY id DESC").fetchall()
    ]
    active_list = archived_messages if current_tab == "archived" else inbox_messages

    if current_tab != "archived" and active_list:
        conn.execute("UPDATE messages SET unread = 0 WHERE archived = 0")
        conn.commit()
        for msg in active_list:
            msg["unread"] = False

    conn.close()

    if search_query:
        q = search_query.lower()
        active_list = [
            m for m in active_list
            if q in m["subject"].lower() or q in m["body"].lower() or q in m["sender"].lower()
        ]

    return render_template(
        "mail.html",
        messages=active_list,
        current_tab=current_tab,
        search_query=search_query,
        inbox_count=len(inbox_messages),
    )


@app.route("/messages/archive/<int:msg_id>", methods=["POST"])
@login_required
def archive_message(msg_id):
    conn = get_db()
    conn.execute(
        "UPDATE messages SET archived = 1, unread = 0 WHERE id = ?",
        (msg_id,),
    )
    conn.commit()
    conn.close()
    return redirect(url_for("view_messages"))


# ==========================================
# 7. SETTINGS ROUTE
# ==========================================

@app.route("/settings", methods=["GET", "POST"])
@login_required
def view_settings():
    notice = request.args.get("notice")
    error = request.args.get("error")
    conn = get_db()
    user = get_logged_in_user(conn)

    if not user or "id" not in user:
        conn.close()
        session.clear()
        return redirect(url_for("login"))

    if request.method == "POST":
        action = (request.form.get("action") or "").strip()
        user_id = user["id"]

        if action == "profile":
            full_name = (request.form.get("full_name") or "").strip()
            email = (request.form.get("email") or "").strip()
            username = (request.form.get("username") or "").strip()
            if not full_name or not username:
                error = "Full name and username are required."
            elif email and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email):
                error = "Please enter a valid email address."
            else:
                duplicate = conn.execute(
                    "SELECT id FROM users WHERE LOWER(username)=LOWER(?) AND id<>?",
                    (username, user_id),
                ).fetchone()
                if duplicate:
                    error = "That username is already in use."
                else:
                    conn.execute(
                        "UPDATE users SET full_name=?, email=?, username=? WHERE id=?",
                        (full_name, email, username, user_id),
                    )
                    conn.commit()
                    session["username"] = username
                    notice = "Profile details saved successfully."

        elif action == "security":
            current_password = request.form.get("current_password") or ""
            new_password = request.form.get("new_password") or ""
            confirm_password = request.form.get("confirm_password") or ""
            password_row = conn.execute(
                "SELECT password_hash FROM users WHERE id=?", (user_id,)
            ).fetchone()
            if not password_row or not check_password_hash(password_row["password_hash"], current_password):
                error = "Your current password is incorrect."
            elif len(new_password) < 8:
                error = "Your new password must contain at least 8 characters."
            elif new_password != confirm_password:
                error = "The new passwords do not match."
            elif new_password == current_password:
                error = "Your new password must be different from your current password."
            else:
                conn.execute(
                    "UPDATE users SET password_hash=? WHERE id=?",
                    (generate_password_hash(new_password), user_id),
                )
                conn.commit()
                notice = "Password updated successfully."

        elif action == "notifications":
            conn.execute(
                """
                UPDATE users
                SET notif_announcements=?, notif_attendance=?, notif_system=?
                WHERE id=?
                """,
                (
                    int(request.form.get("announcements") == "on"),
                    int(request.form.get("attendance") == "on"),
                    int(request.form.get("system") == "on"),
                    user_id,
                ),
            )
            conn.commit()
            notice = "Notification preferences saved."

        elif action == "preferences":
            theme_mode = request.form.get("theme_mode", "Light Mode")
            theme_color = request.form.get("theme_color", "rose")
            language = request.form.get("language", "English")
            if theme_mode not in {"Light Mode", "Dark Mode"}:
                error = "Invalid theme mode."
            elif theme_color not in VALID_PALETTES:
                error = "Invalid color theme. Please choose one of the available palettes."
            elif language not in {"English", "Filipino"}:
                error = "Invalid language."
            else:
                conn.execute(
                    "UPDATE users SET theme_mode=?, theme_color=?, language=? WHERE id=?",
                    (theme_mode, theme_color, language, user_id),
                )
                conn.commit()
                notice = "Website preferences saved."

        elif action == "photo":
            photo = request.files.get("profile_photo")
            if not photo or not photo.filename:
                error = "Choose an image before uploading."
            else:
                ext = os.path.splitext(photo.filename)[1].lower()
                if ext not in ALLOWED_PROFILE_EXTENSIONS:
                    error = "Use a PNG, JPG, JPEG, or WEBP image."
                else:
                    try:
                        pil_image = Image
                        if pil_image is None:
                            from PIL import Image as pil_image
                        photo.stream.seek(0)
                        image_check = pil_image.open(photo.stream)
                        image_check.verify()
                        photo.stream.seek(0)
                        safe_name = f"user_{user_id}_profile{ext}"
                        destination = os.path.join(PROFILE_UPLOAD_DIR, safe_name)
                        photo.save(destination)
                        conn.execute(
                            "UPDATE users SET profile_image=? WHERE id=?",
                            (f"uploads/{safe_name}", user_id),
                        )
                        conn.commit()
                        notice = "Profile photo updated."
                    except Exception:
                        error = "The selected file is not a valid image."

        else:
            error = "Unknown settings action."

        user = get_logged_in_user(conn)

    conn.close()
    return render_template("settings.html", user=user, notice=notice, error=error)


if __name__ == "__main__":
    app.run(debug=True)