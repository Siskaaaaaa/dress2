from datetime import datetime, timedelta
from functools import wraps
import json
import os
from pathlib import Path
from urllib.parse import urljoin, urlparse
from zoneinfo import ZoneInfo

from flask import (
    Flask,
    flash,
    jsonify,
    make_response,
    redirect,
    render_template,
    request,
    session,
    url_for,
)
import openpyxl
from openpyxl import load_workbook
import psycopg
from psycopg.rows import dict_row
from werkzeug.security import check_password_hash
from werkzeug.utils import secure_filename

try:
    import pymysql
    from pymysql.cursors import DictCursor
except ImportError:  # pragma: no cover
    pymysql = None
    DictCursor = None

IS_VERCEL = os.environ.get("VERCEL", "").lower() in {"1", "true"}

app = Flask(__name__)

SECRET_KEY = os.environ.get("FLASK_SECRET_KEY") or os.environ.get("SECRET_KEY")

if IS_VERCEL and not SECRET_KEY:
    raise RuntimeError(
        "FLASK_SECRET_KEY wajib diatur pada Environment Variables Vercel."
    )

app.secret_key = SECRET_KEY or "dev-secret-key-untuk-lokal-saja"
app.permanent_session_lifetime = timedelta(hours=12)

BASE_DIR = os.path.dirname(__file__)
EXCEL_PATH = os.path.join(
    BASE_DIR,
    "Copy of 1. Sewing Performance Desember (update pakai ini).xlsx",
)
STORE_PATH = os.path.join(app.instance_path, "live_pulse_store.json")
WIB = ZoneInfo("Asia/Jakarta")

DATABASE_URL = (
    os.environ.get("DATABASE_URL")
    or os.environ.get("SUPABASE_DB_URL")
    or ""
).strip()
USE_POSTGRES = DATABASE_URL.startswith(("postgres://", "postgresql://"))
if USE_POSTGRES and DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = "postgresql://" + DATABASE_URL[len("postgres://") :]

DB_CONFIG = {
    "host": os.environ.get("MYSQL_HOST", "127.0.0.1"),
    "port": int(os.environ.get("MYSQL_PORT", "3306")),
    "user": os.environ.get("MYSQL_USER", "root"),
    "password": os.environ.get("MYSQL_PASSWORD", ""),
    "database": os.environ.get("MYSQL_DB", "dress2_sewing"),
    "charset": "utf8mb4",
    "cursorclass": DictCursor,
    "autocommit": False,
    "connect_timeout": 5,
}


def _num(val, default=0.0):
    try:
        return float(val) if val is not None else default
    except (TypeError, ValueError):
        return default


def _norm_key(line_code, shift) -> str:
    return f"{str(line_code or '').strip().upper()}|{str(shift or '').strip().upper()}"


def _normalize_date(date_str: str | None) -> str:
    raw = (date_str or "").strip()
    if not raw:
        return datetime.now(WIB).strftime("%Y-%m-%d")
    try:
        return datetime.strptime(raw[:10], "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        return datetime.now(WIB).strftime("%Y-%m-%d")


def _format_date_label(iso_date: str) -> str:
    try:
        return datetime.strptime(iso_date, "%Y-%m-%d").strftime("%d %b %Y")
    except ValueError:
        return iso_date


def _format_updated_at(raw_val: str | None) -> str:
    val = str(raw_val or "").strip()
    if not val:
        return "-"
    if len(val) in (5, 8) and val[2] == ":":
        return f"{val[:5]} WIB"
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S"):
        try:
            dt = datetime.strptime(val[:19], fmt).replace(tzinfo=WIB)
            return dt.strftime("%d %b %Y, %H:%M WIB")
        except ValueError:
            continue
    return val


def _get_excel_updated_at() -> str:
    if not os.path.exists(EXCEL_PATH):
        return "-"
    ts = datetime.fromtimestamp(os.path.getmtime(EXCEL_PATH), tz=WIB)
    return ts.strftime("%d %b %Y, %H:%M WIB")


def _is_safe_url(target: str | None) -> bool:
    if not target:
        return False
    ref_url = urlparse(request.host_url)
    test_url = urlparse(urljoin(request.host_url, target))
    return test_url.scheme in ("http", "https") and ref_url.netloc == test_url.netloc


def get_db_conn():
    if USE_POSTGRES:
        db_url = DATABASE_URL
        if "sslmode=" not in db_url:
            db_url += ("&" if "?" in db_url else "?") + "sslmode=require"
        return psycopg.connect(
            db_url,
            row_factory=dict_row,
            autocommit=False,
            connect_timeout=10,
            prepare_threshold=None,
        )
    if IS_VERCEL:
        raise RuntimeError(
            "DATABASE_URL PostgreSQL Supabase belum diatur pada Environment Variables Vercel."
        )
    if pymysql is None:
        raise RuntimeError("pymysql tidak terpasang dan DATABASE_URL belum diatur.")
    return pymysql.connect(**DB_CONFIG)


def _db_error_message() -> str:
    if USE_POSTGRES:
        return "Koneksi database PostgreSQL/Supabase gagal. Periksa DATABASE_URL di Vercel."
    return "Koneksi database MySQL gagal. Pastikan MySQL di XAMPP sudah aktif."


def _get_user_by_email(email: str) -> tuple[dict | None, str | None]:
    email_norm = email.strip().lower()
    try:
        conn = get_db_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT id, email, password_hash, role FROM users WHERE LOWER(email) = %s LIMIT 1",
                    (email_norm,),
                )
                return cur.fetchone(), None
        finally:
            conn.close()
    except Exception as exc:
        app.logger.warning("DB get user failed: %s", exc)
        return None, str(exc)


def _load_pulse_store() -> dict:
    if IS_VERCEL or not os.path.exists(STORE_PATH):
        return {"schedules": {}, "hourly": [], "updated_at": ""}
    try:
        with open(STORE_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            data.setdefault("schedules", {})
            data.setdefault("hourly", [])
            data.setdefault("updated_at", "")
            return data
    except (OSError, json.JSONDecodeError):
        pass
    return {"schedules": {}, "hourly": [], "updated_at": ""}


def _save_pulse_store(data: dict) -> None:
    if IS_VERCEL:
        return
    try:
        os.makedirs(os.path.dirname(STORE_PATH), exist_ok=True)
        tmp_path = f"{STORE_PATH}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, STORE_PATH)
    except OSError as exc:
        app.logger.warning("Store JSON save skipped: %s", exc)


def _load_pulse_store_by_date(tanggal: str) -> dict:
    target_date = _normalize_date(tanggal)
    store = _load_pulse_store()

    schedules = {}
    for k, v in (store.get("schedules") or {}).items():
        if not isinstance(v, dict):
            continue
        tgl = str(v.get("tanggal") or "").strip()[:10]
        if tgl == target_date:
            schedules[k] = v

    hourly = [
        h
        for h in (store.get("hourly") or [])
        if isinstance(h, dict) and str(h.get("tanggal") or "").strip()[:10] == target_date
    ]

    updated_at = ""
    if hourly:
        updated_at = hourly[-1].get("updated_at", "")
    elif schedules:
        updated_at = list(schedules.values())[-1].get("updated_at", "")

    return {"schedules": schedules, "hourly": hourly, "updated_at": updated_at}


def _load_pulse_from_db(tanggal: str | None = None) -> dict | None:
    target_date = _normalize_date(tanggal)
    try:
        conn = get_db_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT tanggal, line_code, shift, buyer_style, daily_plan, work_plan, working_min, start_time, updated_at
                    FROM d2_line_schedules
                    WHERE tanggal = %s
                    ORDER BY line_code, shift
                    """,
                    (target_date,),
                )
                sched_rows = cur.fetchall()
                cur.execute(
                    """
                    SELECT
                        s.tanggal,
                        s.line_code,
                        s.shift,
                        h.jam_ke,
                        h.work_plan,
                        h.actual_pcs,
                        h.updated_at
                    FROM d2_hourly_outputs h
                    JOIN d2_line_schedules s ON s.id = h.schedule_id
                    WHERE s.tanggal = %s
                    ORDER BY h.id ASC
                    """,
                    (target_date,),
                )
                hourly_rows = cur.fetchall()
        finally:
            conn.close()

        schedules = {}
        for r in sched_rows:
            line_code = str(r.get("line_code") or "").strip().upper()
            shift = str(r.get("shift") or "").strip().upper()
            item = {
                "tanggal": str(r.get("tanggal") or "")[:10],
                "line_code": line_code,
                "shift": shift,
                "buyer_style": str(r.get("buyer_style") or ""),
                "daily_plan": _num(r.get("daily_plan"), 0),
                "work_plan": _num(r.get("work_plan"), 0),
                "working_min": int(_num(r.get("working_min"), 0)),
                "start_time": str(r.get("start_time") or "07:00"),
                "updated_at": str(r.get("updated_at") or ""),
            }
            schedules[_norm_key(line_code, shift)] = item

        hourly = [
            {
                "tanggal": str(h.get("tanggal") or "")[:10],
                "line_code": str(h.get("line_code") or "").strip().upper(),
                "shift": str(h.get("shift") or "").strip().upper(),
                "jam_ke": int(_num(h.get("jam_ke"), 1)),
                "work_plan": _num(h.get("work_plan"), 0),
                "actual_pcs": _num(h.get("actual_pcs"), 0),
                "updated_at": str(h.get("updated_at") or ""),
            }
            for h in hourly_rows
        ]

        updated_at = ""
        if hourly:
            updated_at = hourly[-1].get("updated_at", "")
        elif schedules:
            updated_at = list(schedules.values())[-1].get("updated_at", "")

        return {"schedules": schedules, "hourly": hourly, "updated_at": updated_at}
    except Exception as exc:
        app.logger.warning("DB load pulse failed: %s", exc)
        return None



def _save_pulse_to_db(schedule: dict, hourly_entry: dict) -> bool:
    """
    Simpan schedule dan hourly output ke database.

    Mendukung:
    - PostgreSQL / Supabase
    - MySQL

    Fitur:
    - Normalisasi nama field.
    - Mendukung beberapa nama alternatif untuk actual PCS.
    - Mendapatkan schedule_id setelah insert/update.
    - Menggunakan satu koneksi dan satu transaksi.
    - Rollback jika terjadi kegagalan.
    """

    from datetime import datetime

    conn = None

    def get_value(data, *keys, default=None):
        """Ambil nilai pertama yang tersedia dari beberapa kemungkinan key."""
        if not isinstance(data, dict):
            return default

        for key in keys:
            if key in data and data[key] is not None:
                return data[key]

        return default

    def to_number(value, default=0):
        """Pastikan nilai numerik valid."""
        if value is None or value == "":
            return default

        try:
            if isinstance(value, str):
                value = value.replace(",", "").strip()

            return float(value)
        except (TypeError, ValueError):
            return default

    def get_row_id(row, description=None):
        """Mendukung hasil fetchone berbentuk dict maupun tuple."""
        if not row:
            return None

        if isinstance(row, dict):
            return row.get("id")

        if description:
            columns = [
                getattr(col, "name", None) or col[0]
                for col in description
            ]

            if "id" in columns:
                return row[columns.index("id")]

        return row[0] if row else None

    try:
        # ==========================================
        # 1. VALIDASI INPUT
        # ==========================================
        if not isinstance(schedule, dict):
            raise ValueError("Data schedule harus berupa dictionary.")

        if not isinstance(hourly_entry, dict):
            raise ValueError("Data hourly_entry harus berupa dictionary.")

        now = datetime.now()

        # ==========================================
        # 2. NORMALISASI DATA SCHEDULE
        # ==========================================
        schedule_data = {
            "tanggal": get_value(
                schedule, "tanggal", "date"
            ),

            "line_code": get_value(
                schedule, "line_code", "line", "line_name"
            ),

            "shift": get_value(
                schedule, "shift", default="1"
            ),

            "buyer_style": get_value(
                schedule, "buyer_style", "style", default=""
            ),

            "daily_plan": to_number(
                get_value(
                    schedule,
                    "daily_plan",
                    "plan_pcs",
                    "plan",
                    default=0
                )
            ),

            "work_plan": to_number(
                get_value(
                    schedule,
                    "work_plan",
                    "hourly_plan",
                    "plan_jam",
                    default=0
                )
            ),

            "working_min": to_number(
                get_value(
                    schedule,
                    "working_min",
                    "working_minutes",
                    default=0
                )
            ),

            "start_time": get_value(
                schedule, "start_time", default=None
            ),

            "updated_at": get_value(
                schedule, "updated_at", default=now
            ),
        }

        if not schedule_data["tanggal"]:
            raise ValueError("Tanggal schedule tidak ditemukan.")

        if not schedule_data["line_code"]:
            raise ValueError("Line code schedule tidak ditemukan.")

        # ==========================================
        # 3. NORMALISASI DATA HOURLY
        # ==========================================
        actual_value = get_value(
            hourly_entry,
            "actual_pcs",
            "actual",
            "output_pcs",
            "pcs_actual",
            "nilai",
            default=0
        )

        hourly_data = {
            "jam_ke": get_value(
                hourly_entry,
                "jam_ke",
                "hour",
                "jam",
                default=1
            ),

            "work_plan": to_number(
                get_value(
                    hourly_entry,
                    "work_plan",
                    "plan_pcs",
                    "hourly_plan",
                    "plan",
                    default=schedule_data["work_plan"]
                )
            ),

            "actual_pcs": to_number(actual_value),

            "updated_at": get_value(
                hourly_entry,
                "updated_at",
                default=schedule_data["updated_at"]
            ),
        }

        # Pastikan jam_ke berupa angka
        try:
            hourly_data["jam_ke"] = int(hourly_data["jam_ke"])
        except (TypeError, ValueError):
            raise ValueError(
                f"Nilai jam_ke tidak valid: {hourly_data['jam_ke']}"
            )

        if hourly_data["jam_ke"] <= 0:
            raise ValueError("jam_ke harus lebih besar dari 0.")

        # ==========================================
        # 4. BENTUK KONEKSI DATABASE
        # ==========================================
        conn = get_db_conn()

        if conn is None:
            raise RuntimeError("Koneksi database tidak tersedia.")

        # ==========================================
        # 5. SIMPAN / UPDATE SCHEDULE
        # ==========================================
        with conn.cursor() as cur:

            if USE_POSTGRES:

                cur.execute(
                    """
                    INSERT INTO d2_line_schedules
                    (
                        tanggal,
                        line_code,
                        shift,
                        buyer_style,
                        daily_plan,
                        work_plan,
                        working_min,
                        start_time,
                        updated_at
                    )
                    VALUES
                    (
                        %(tanggal)s,
                        %(line_code)s,
                        %(shift)s,
                        %(buyer_style)s,
                        %(daily_plan)s,
                        %(work_plan)s,
                        %(working_min)s,
                        %(start_time)s,
                        %(updated_at)s
                    )
                    ON CONFLICT (tanggal, line_code, shift)
                    DO UPDATE SET
                        buyer_style = EXCLUDED.buyer_style,
                        daily_plan = EXCLUDED.daily_plan,
                        work_plan = EXCLUDED.work_plan,
                        working_min = EXCLUDED.working_min,
                        start_time = EXCLUDED.start_time,
                        updated_at = EXCLUDED.updated_at
                    RETURNING id
                    """,
                    schedule_data
                )

                row = cur.fetchone()
                schedule_id = get_row_id(row, cur.description)

            else:

                cur.execute(
                    """
                    INSERT INTO d2_line_schedules
                    (
                        tanggal,
                        line_code,
                        shift,
                        buyer_style,
                        daily_plan,
                        work_plan,
                        working_min,
                        start_time,
                        updated_at
                    )
                    VALUES
                    (
                        %(tanggal)s,
                        %(line_code)s,
                        %(shift)s,
                        %(buyer_style)s,
                        %(daily_plan)s,
                        %(work_plan)s,
                        %(working_min)s,
                        %(start_time)s,
                        %(updated_at)s
                    )
                    ON DUPLICATE KEY UPDATE
                        id = LAST_INSERT_ID(id),
                        buyer_style = VALUES(buyer_style),
                        daily_plan = VALUES(daily_plan),
                        work_plan = VALUES(work_plan),
                        working_min = VALUES(working_min),
                        start_time = VALUES(start_time),
                        updated_at = VALUES(updated_at)
                    """,
                    schedule_data
                )

                schedule_id = cur.lastrowid

            # ======================================
            # 6. AMBIL ULANG SCHEDULE ID JIKA KOSONG
            # ======================================
            if not schedule_id:

                cur.execute(
                    """
                    SELECT id
                    FROM d2_line_schedules
                    WHERE tanggal = %s
                      AND line_code = %s
                      AND shift = %s
                    LIMIT 1
                    """,
                    (
                        schedule_data["tanggal"],
                        schedule_data["line_code"],
                        schedule_data["shift"]
                    )
                )

                row = cur.fetchone()
                schedule_id = get_row_id(row, cur.description)

            if not schedule_id:
                raise RuntimeError(
                    "Gagal mendapatkan schedule_id dari d2_line_schedules."
                )

            # ==========================================
            # 7. SIMPAN / UPDATE HOURLY OUTPUT
            # ==========================================
            payload_hourly = {
                "schedule_id": schedule_id,
                "jam_ke": hourly_data["jam_ke"],
                "work_plan": hourly_data["work_plan"],
                "actual_pcs": hourly_data["actual_pcs"],
                "updated_at": hourly_data["updated_at"],
            }

            if USE_POSTGRES:

                cur.execute(
                    """
                    INSERT INTO d2_hourly_outputs
                    (
                        schedule_id,
                        jam_ke,
                        work_plan,
                        actual_pcs,
                        updated_at
                    )
                    VALUES
                    (
                        %(schedule_id)s,
                        %(jam_ke)s,
                        %(work_plan)s,
                        %(actual_pcs)s,
                        %(updated_at)s
                    )
                    ON CONFLICT (schedule_id, jam_ke)
                    DO UPDATE SET
                        work_plan = EXCLUDED.work_plan,
                        actual_pcs = EXCLUDED.actual_pcs,
                        updated_at = EXCLUDED.updated_at
                    """,
                    payload_hourly
                )

            else:

                cur.execute(
                    """
                    INSERT INTO d2_hourly_outputs
                    (
                        schedule_id,
                        jam_ke,
                        work_plan,
                        actual_pcs,
                        updated_at
                    )
                    VALUES
                    (
                        %(schedule_id)s,
                        %(jam_ke)s,
                        %(work_plan)s,
                        %(actual_pcs)s,
                        %(updated_at)s
                    )
                    ON DUPLICATE KEY UPDATE
                        work_plan = VALUES(work_plan),
                        actual_pcs = VALUES(actual_pcs),
                        updated_at = VALUES(updated_at)
                    """,
                    payload_hourly
                )

        # ==========================================
        # 8. COMMIT TRANSAKSI
        # ==========================================
        conn.commit()

        app.logger.info(
            "DB pulse berhasil disimpan: tanggal=%s, line=%s, shift=%s, jam=%s, plan=%s, actual=%s",
            schedule_data["tanggal"],
            schedule_data["line_code"],
            schedule_data["shift"],
            hourly_data["jam_ke"],
            hourly_data["work_plan"],
            hourly_data["actual_pcs"]
        )

        return True

    except Exception as exc:

        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass

        app.logger.exception(
            "DB save pulse failed: %s",
            exc
        )

        return False

    finally:

        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass

def get_pulse_data(tanggal: str | None = None) -> dict:
    target_date = _normalize_date(tanggal)
    db_data = _load_pulse_from_db(target_date)
    if db_data is not None:
        return db_data
    if IS_VERCEL:
        return {"schedules": {}, "hourly": [], "updated_at": ""}
    return _load_pulse_store_by_date(target_date)


def _latest_hourly_by_key(hourly: list[dict]) -> dict[str, float]:
    best_jam: dict[str, int] = {}
    latest_val: dict[str, float] = {}
    for h in hourly:
        key = _norm_key(h.get("line_code"), h.get("shift"))
        if key == "|":
            continue
        jk = int(_num(h.get("jam_ke"), 0))
        val = _num(h.get("actual_pcs"), 0)
        if key not in best_jam or jk >= best_jam[key]:
            best_jam[key] = jk
            latest_val[key] = val
    return latest_val


def login_required_for_input(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if not session.get("user_email"):
            session["next_url"] = request.full_path if request.query_string else request.path
            flash("Silakan login terlebih dahulu untuk memasukkan data.", "error")
            return redirect(url_for("login", next=request.path))
        return view_func(*args, **kwargs)

    return wrapped


def role_required(*roles):
    def decorator(view_func):
        @wraps(view_func)
        def wrapped(*args, **kwargs):
            if not session.get("user_email"):
                session["next_url"] = request.full_path if request.query_string else request.path
                flash("Silakan login terlebih dahulu untuk mengakses halaman ini.", "error")
                return redirect(url_for("login", next=request.path))
            if session.get("user_role") not in roles:
                flash("Akun Anda tidak memiliki akses ke halaman ini.", "error")
                return redirect(url_for("dashboard"))
            return view_func(*args, **kwargs)

        return wrapped

    return decorator



def load_excel_dashboard():
    """
    Membaca data dashboard dari Excel.

    Mengembalikan struktur:
    kpi, weekly, trend, chiefs, lines.

    Catatan:
    Fungsi ini tetap menggunakan Excel sebagai sumber data.
    Belum mengambil data hasil input/upload dari Supabase.
    """

    fallback = {
        "kpi": {
            "periode_label": "-",
            "no_of_line": 0,
            "hari_kerja": 0,
            "actual_mtd": 0,
            "plan_mtd": 0,
            "ach_mtd": 0,
            "net_var_mtd": 0,
            "prod_mtd": 0,
            "prod_budget_mc": 0,
            "act_per_day": 0,
            "plan_per_day": 0,
            "prod_bulan": 0,
            "mc_used_bulan": 0,
        },
        "weekly": [],
        "trend": [],
        "chiefs": [],
        "lines": [],
    }

    wb = None

    # --------------------------------------------------
    # 1. VALIDASI FILE EXCEL
    # --------------------------------------------------
    try:
        if not EXCEL_PATH or not os.path.isfile(EXCEL_PATH):
            app.logger.warning(
                "Dashboard Excel tidak ditemukan: %s",
                EXCEL_PATH
            )
            return fallback

        # --------------------------------------------------
        # 2. BACA WORKBOOK
        # --------------------------------------------------
        wb = openpyxl.load_workbook(
            EXCEL_PATH,
            read_only=True,
            data_only=True
        )

        if "DASHBOARD" not in wb.sheetnames:
            app.logger.warning(
                "Worksheet DASHBOARD tidak ditemukan."
            )
            return fallback

        ws_d = wb["DASHBOARD"]

        # --------------------------------------------------
        # 3. HELPER PEMBACAAN DATA
        # --------------------------------------------------
        def cell_value(ws, cell, default=None):
            try:
                value = ws[cell].value
                return default if value is None else value
            except Exception:
                return default

        def number(value, default=0):
            try:
                if value is None or str(value).strip() == "":
                    return default

                return _num(value, default)

            except (TypeError, ValueError, OverflowError):
                return default

        def safe_text(value, default="-"):
            if value is None:
                return default

            result = str(value).strip()

            return result if result else default

        def format_date(value):
            if value is None:
                return ""

            if isinstance(value, (datetime,)):
                return value.strftime("%d %b")

            return str(value).strip()

        # --------------------------------------------------
        # 4. KPI DASHBOARD
        # --------------------------------------------------
        actual_mtd = number(
            cell_value(ws_d, "B11"),
            0
        )

        plan_mtd = number(
            cell_value(ws_d, "B12"),
            0
        )

        ach_default = (
            actual_mtd / plan_mtd
            if plan_mtd > 0
            else 0
        )

        kpi = {
            "periode_label": safe_text(
                cell_value(ws_d, "B3"),
                "-"
            ),

            "no_of_line": int(number(
                cell_value(ws_d, "F6"),
                0
            )),

            "hari_kerja": int(number(
                cell_value(ws_d, "H8"),
                0
            )),

            "actual_mtd": actual_mtd,

            "plan_mtd": plan_mtd,

            "ach_mtd": number(
                cell_value(ws_d, "D11"),
                ach_default
            ),

            "net_var_mtd": number(
                cell_value(ws_d, "F11"),
                actual_mtd - plan_mtd
            ),

            "prod_mtd": number(
                cell_value(ws_d, "J11"),
                0
            ),

            "prod_budget_mc": number(
                cell_value(ws_d, "F8"),
                0
            ),

            "act_per_day": number(
                cell_value(ws_d, "B15"),
                0
            ),

            "plan_per_day": number(
                cell_value(ws_d, "D15"),
                0
            ),

            "prod_bulan": number(
                cell_value(ws_d, "B6"),
                0
            ),

            "mc_used_bulan": number(
                cell_value(ws_d, "H6"),
                0
            ),
        }

        # --------------------------------------------------
        # 5. WEEKLY DATA
        # --------------------------------------------------
        weekly = []

        if "WEEKLY" in wb.sheetnames:
            ws_w = wb["WEEKLY"]

            for row in ws_w.iter_rows(
                min_row=6,
                max_row=ws_w.max_row,
                min_col=2,
                max_col=10,
                values_only=True
            ):
                wk = row[0]

                if wk is None:
                    continue

                weekly.append({
                    "week": wk,
                    "tgl_mulai": format_date(row[1]),
                    "tgl_akhir": format_date(row[2]),
                    "plan_week": number(row[4], 0),
                    "start_up": int(number(row[6], 0)),
                    "running": int(number(row[7], 0)),
                    "off": int(number(row[8], 0)),
                })

        # --------------------------------------------------
        # 6. TREND DATA
        # --------------------------------------------------
        trend = []

        if "TREND" in wb.sheetnames:
            ws_t = wb["TREND"]

            for row_index, row in enumerate(
                ws_t.iter_rows(
                    min_row=6,
                    max_row=ws_t.max_row,
                    min_col=2,
                    max_col=8,
                    values_only=True
                ),
                start=6
            ):
                tgl = row[0]
                plan = row[5]
                act = row[6]

                if tgl is None:
                    continue

                if act is None and plan is None:
                    continue

                trend.append({
                    "tgl": int(number(tgl, row_index - 5)),
                    "plan": number(plan, 0),
                    "actual": (
                        number(act, 0)
                        if act is not None
                        else None
                    ),
                })

        # --------------------------------------------------
        # 7. CHIEF DATA
        # --------------------------------------------------
        chiefs = []

        for row in ws_d.iter_rows(
            min_row=43,
            max_row=ws_d.max_row,
            min_col=2,
            max_col=9,
            values_only=True
        ):
            chief_name = row[0]

            if chief_name is None:
                continue

            chief_text = safe_text(chief_name, "")

            if not chief_text:
                continue

            if chief_text.upper().startswith("TOTAL"):
                continue

            plan_b = number(row[2], 0)
            plan_m = number(row[3], 0)
            act_m = number(row[4], 0)
            var_m = number(row[5], act_m - plan_m)

            ach_default = (
                act_m / plan_m
                if plan_m > 0
                else 0
            )

            chiefs.append({
                "chief": chief_text,
                "plan_bulan": plan_b,
                "plan_mtd": plan_m,
                "actual_mtd": act_m,
                "variance": var_m,
                "ach": number(row[6], ach_default),
                "remarks": safe_text(row[7], ""),
            })

            # Batasi pembacaan pada area chief yang ditentukan.
            if len(chiefs) >= 5:
                break

        # --------------------------------------------------
        # 8. LINE DATA
        # --------------------------------------------------
        lines = []

        for row in ws_d.iter_rows(
            min_row=51,
            max_row=min(ws_d.max_row, 100),
            min_col=2,
            max_col=9,
            values_only=True
        ):
            line_code = row[0]
            supervisor = row[1]

            if line_code is None and supervisor is None:
                break

            if line_code is None:
                continue

            code_str = safe_text(line_code, "")

            if not code_str:
                continue

            if code_str.upper().startswith("TOTAL"):
                continue

            plan_b = number(row[2], 0)
            plan_m = number(row[3], 0)
            act_m = number(row[4], 0)
            var_m = number(row[5], act_m - plan_m)

            ach_default = (
                act_m / plan_m
                if plan_m > 0
                else 0
            )

            lines.append({
                "line": code_str,
                "supervisor": safe_text(supervisor, "-"),

                # Jangan menyamakan chief dengan supervisor
                # jika sumber chief belum tersedia.
                "chief": "-",

                "plan_bulan": plan_b,
                "plan_mtd": plan_m,
                "actual_mtd": act_m,
                "variance": var_m,
                "ach": number(row[6], ach_default),
                "remarks": safe_text(row[7], ""),
            })

        # --------------------------------------------------
        # 9. FALLBACK DATA LINE DARI PRODUCTIVITY
        # --------------------------------------------------
        if not lines and "PRODUCTIVITY" in wb.sheetnames:
            ws_p = wb["PRODUCTIVITY"]

            for row in ws_p.iter_rows(
                min_row=11,
                max_row=min(ws_p.max_row, 100),
                min_col=2,
                max_col=7,
                values_only=True
            ):
                line_code = row[0]

                if line_code is None:
                    continue

                plan_m = number(row[4], 0)
                act_m = number(row[5], 0)

                ach = (
                    act_m / plan_m
                    if plan_m > 0
                    else 0
                )

                lines.append({
                    "line": safe_text(line_code, ""),
                    "supervisor": safe_text(row[1], "-"),
                    "chief": "-",
                    "mp": int(number(row[2], 0)),
                    "plan_bulan": 0,
                    "plan_mtd": plan_m,
                    "actual_mtd": act_m,
                    "variance": act_m - plan_m,
                    "ach": ach,
                    "remarks": "",
                })

        # --------------------------------------------------
        # 10. HASIL AKHIR
        # --------------------------------------------------
        result = {
            "kpi": kpi,
            "weekly": weekly,
            "trend": trend,
            "chiefs": chiefs,
            "lines": lines,
        }

        app.logger.info(
            "Dashboard Excel berhasil dibaca: "
            "weekly=%s, trend=%s, chiefs=%s, lines=%s",
            len(weekly),
            len(trend),
            len(chiefs),
            len(lines)
        )

        return result

    except Exception:
        app.logger.exception(
            "Gagal membaca data Excel Dashboard."
        )

        return fallback

    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                app.logger.warning(
                    "Gagal menutup workbook Excel."
                )

def build_live_pulse_payload(tanggal: str | None = None):
    """
    Membentuk Dashboard berdasarkan:
    - Import Excel
    - Schedule
    - Hourly Monitoring
    - Weekly Performance

    ACTUAL = output produksi.
    PLAN = target produksi.
    LOADING dan JAM = metrik terpisah.
    """

    from datetime import date, timedelta

    target_date = _normalize_date(tanggal)

    # =========================================================
    # HELPER
    # =========================================================
    def get_value(row, *keys, default=None):
        for key in keys:
            value = row.get(key)
            if value is not None and str(value).strip() != "":
                return value
        return default

    def line_key(value):
        value = str(value or "").strip().upper()
        value = value.replace("LINE ", "").replace("LINE", "")
        return value.strip()

    def parse_date(value):
        if not value:
            return None

        if isinstance(value, date):
            return value

        try:
            return date.fromisoformat(str(value)[:10])
        except (ValueError, TypeError):
            return None

    def empty_line(code):
        return {
            "line": code,
            "chief": "-",
            "supervisor": "-",
            "mp": 0,
            "plan_mtd": 0.0,
            "actual_mtd": 0.0,
            "plan_per_day": 0.0,
            "actual_per_day": 0.0,
            "loading_per_day": 0.0,
            "jam_per_day": 0.0,
        }

    # =========================================================
    # 1. DATA DASAR
    # =========================================================
    base = load_excel_dashboard() or {}
    kpi = dict(base.get("kpi") or {})

    store = get_pulse_data(target_date) or {}

    schedules = store.get("schedules") or {}
    hourly = store.get("hourly") or []

    # =========================================================
    # 2. AMBIL DATA IMPORT DALAM BULAN TERPILIH
    # =========================================================
    parsed_target = parse_date(target_date)

    monthly_imports = []
    daily_imports = []

    if parsed_target:
        month_start = parsed_target.replace(day=1)

        if parsed_target.month == 12:
            next_month = date(parsed_target.year + 1, 1, 1)
        else:
            next_month = date(
                parsed_target.year,
                parsed_target.month + 1,
                1
            )

        current_day = month_start

        while current_day < next_month:
            day_string = current_day.isoformat()

            try:
                rows = _load_imported_perf_by_date(day_string) or []

                for original in rows:
                    row = dict(original)

                    row_date = parse_date(
                        get_value(
                            row,
                            "tanggal",
                            "date",
                            "tgl",
                            "tanggal_produksi",
                            default=day_string
                        )
                    )

                    if row_date is None:
                        row_date = current_day

                    if not (month_start <= row_date < next_month):
                        continue

                    row["_dashboard_date"] = row_date.isoformat()
                    monthly_imports.append(row)

            except Exception:
                app.logger.exception(
                    "Gagal membaca import tanggal %s",
                    day_string
                )

            current_day += timedelta(days=1)

    # =========================================================
    # 3. HINDARI DATA DUPLIKAT
    # =========================================================
    def unique_rows(rows):
        result = []
        seen = set()

        for row in rows:
            identity = (
                row.get("_dashboard_date"),
                str(get_value(
                    row, "line", "line_code", "line_no",
                    "line_number", default=""
                )),
                str(get_value(
                    row, "jenis", "type", default=""
                )).upper(),
                str(get_value(
                    row, "nilai", "value", default=""
                )),
                str(get_value(
                    row, "keterangan", "description", default=""
                )),
            )

            if identity in seen:
                continue

            seen.add(identity)
            result.append(row)

        return result

    monthly_imports = unique_rows(monthly_imports)

    daily_imports = [
        row for row in monthly_imports
        if row.get("_dashboard_date") == target_date
    ]

    imported_available = bool(monthly_imports)

    # =========================================================
    # 4. HITUNG DATA IMPORT
    # =========================================================
    monthly_actual = 0.0
    monthly_plan = 0.0

    daily_actual = 0.0
    daily_plan = 0.0
    daily_loading = 0.0
    daily_jam = 0.0

    line_imports = {}
    trend_map = {}

    for row in monthly_imports:

        jenis = str(
            get_value(row, "jenis", "type", default="")
        ).strip().upper()

        nilai = _num(
            get_value(row, "nilai", "value", default=0),
            0
        )

        row_date = row["_dashboard_date"]

        if row_date not in trend_map:
            trend_map[row_date] = {
                "tgl": int(row_date[-2:]),
                "actual": 0.0,
                "plan": 0.0,
            }

        if jenis == "ACTUAL":
            monthly_actual += nilai
            trend_map[row_date]["actual"] += nilai

        elif jenis == "PLAN":
            monthly_plan += nilai
            trend_map[row_date]["plan"] += nilai

        raw_line = get_value(
            row,
            "line",
            "line_code",
            "line_no",
            "line_number",
            default=None
        )

        code = line_key(raw_line)

        if not code:
            continue

        if code not in line_imports:
            line_imports[code] = {
                "actual_mtd": 0.0,
                "plan_mtd": 0.0,
                "actual_per_day": 0.0,
                "plan_per_day": 0.0,
                "loading_per_day": 0.0,
                "jam_per_day": 0.0,
            }

        item = line_imports[code]
        is_target_day = row_date == target_date

        if jenis == "ACTUAL":
            item["actual_mtd"] += nilai

            if is_target_day:
                item["actual_per_day"] += nilai

        elif jenis == "PLAN":
            item["plan_mtd"] += nilai

            if is_target_day:
                item["plan_per_day"] += nilai

        elif jenis == "LOADING" and is_target_day:
            item["loading_per_day"] += nilai

        elif jenis == "JAM" and is_target_day:
            item["jam_per_day"] += nilai

    # =========================================================
    # 5. HITUNG TOTAL DATA HARIAN
    # =========================================================
    for row in daily_imports:

        jenis = str(
            get_value(row, "jenis", "type", default="")
        ).strip().upper()

        nilai = _num(
            get_value(row, "nilai", "value", default=0),
            0
        )

        if jenis == "ACTUAL":
            daily_actual += nilai

        elif jenis == "PLAN":
            daily_plan += nilai

        elif jenis == "LOADING":
            daily_loading += nilai

        elif jenis == "JAM":
            daily_jam += nilai

    # =========================================================
    # 6. FALLBACK SCHEDULE DAN HOURLY
    # =========================================================
    latest_by_key = _latest_hourly_by_key(hourly)

    actual_by_line = {}

    for key, value in latest_by_key.items():
        code = line_key(str(key).split("|", 1)[0])

        if not code:
            continue

        actual_by_line[code] = (
            actual_by_line.get(code, 0.0)
            + _num(value, 0)
        )

    schedule_plan = sum(
        _num(schedule.get("daily_plan"), 0)
        for schedule in schedules.values()
    )

    hourly_actual = sum(actual_by_line.values())

    if daily_imports:
        kpi["act_per_day"] = daily_actual
        kpi["plan_per_day"] = daily_plan
    else:
        kpi["act_per_day"] = hourly_actual
        kpi["plan_per_day"] = schedule_plan

    kpi["loading_per_day"] = daily_loading
    kpi["jam_per_day"] = daily_jam

    # =========================================================
    # 7. KPI MTD
    # =========================================================
    if imported_available:
        actual_mtd = monthly_actual
        plan_mtd = monthly_plan

        kpi["actual_mtd"] = actual_mtd
        kpi["plan_mtd"] = plan_mtd
    else:
        actual_mtd = _num(kpi.get("actual_mtd"), 0)
        plan_mtd = _num(kpi.get("plan_mtd"), 0)

    kpi["net_var_mtd"] = actual_mtd - plan_mtd

    kpi["ach_mtd"] = (
        actual_mtd / plan_mtd
        if plan_mtd > 0 else 0
    )

    daily_actual = _num(kpi.get("act_per_day"), 0)
    daily_plan = _num(kpi.get("plan_per_day"), 0)

    kpi["net_var_day"] = daily_actual - daily_plan

    kpi["ach_day"] = (
        daily_actual / daily_plan
        if daily_plan > 0 else 0
    )

    # =========================================================
    # 8. DATA LINE
    # =========================================================
    by_code = {}

    for original in base.get("lines") or []:
        row = dict(original)

        code = line_key(
            get_value(row, "line", "line_code")
        )

        if code:
            by_code[code] = row

    for schedule in schedules.values():

        code = line_key(schedule.get("line_code"))

        if not code:
            continue

        if code not in by_code:
            by_code[code] = empty_line(code)

        item = by_code[code]

        item["plan_per_day"] = _num(
            schedule.get("daily_plan"), 0
        )

        if schedule.get("buyer_style"):
            item["chief"] = schedule.get("buyer_style")
            item["supervisor"] = schedule.get("buyer_style")

    for code, imported in line_imports.items():

        if code not in by_code:
            by_code[code] = empty_line(code)

        by_code[code].update(imported)

    lines_from_db = []

    for code, original in by_code.items():

        item = dict(original)
        item["line"] = item.get("line") or code

        for field in (
            "actual_mtd",
            "plan_mtd",
            "actual_per_day",
            "plan_per_day",
            "loading_per_day",
            "jam_per_day",
        ):
            item[field] = _num(item.get(field), 0)

        lines_from_db.append(item)

    lines_from_db.sort(
        key=lambda row: str(row.get("line", ""))
    )

    # =========================================================
    # 9. TREND
    # =========================================================
    if imported_available:
        trend = [
            trend_map[key]
            for key in sorted(trend_map)
        ]
    else:
        trend = base.get("trend") or []

    # =========================================================
    # 10. HOURLY VARIANCE
    # =========================================================
    hourly_variance = []

    for item in hourly[-10:]:

        plan_hour = _num(item.get("work_plan"), 0)
        actual_hour = _num(item.get("actual_pcs"), 0)

        hourly_variance.append({
            "line": f"Line {item.get('line_code', '-')}",
            "shift": (
                f"{item.get('shift', 'SHIFT')} "
                f"· HOUR {item.get('jam_ke', '-')}"
            ),
            "plan": plan_hour,
            "actual": actual_hour,
            "variance": actual_hour - plan_hour,
        })

    # =========================================================
    # 11. WEEKLY PERFORMANCE
    # =========================================================
    weekly_payload = {}

    weekly_loader = globals().get(
        "load_weekly_performance_payload"
    )

    if callable(weekly_loader):
        try:
            weekly_payload = weekly_loader() or {}
        except Exception:
            app.logger.exception(
                "Gagal memuat Weekly Performance"
            )
            weekly_payload = {}
    else:
        app.logger.warning(
            "Fungsi load_weekly_performance_payload "
            "belum ditemukan."
        )

    weekly_rows = weekly_payload.get("rows") or []

    # =========================================================
    # 12. WAKTU UPDATE
    # =========================================================
    raw_updated = store.get("updated_at") or ""

    if not raw_updated:
        for row in reversed(monthly_imports):
            raw_updated = get_value(
                row,
                "updated_at",
                "created_at",
                default=""
            )

            if raw_updated:
                break

    # =========================================================
    # 13. CHIEFS
    # =========================================================
    chiefs = base.get("chiefs") or []

    if not chiefs:
        chiefs = sorted({
            str(row.get("chief"))
            for row in lines_from_db
            if row.get("chief") and row.get("chief") != "-"
        })

    # =========================================================
    # 14. RINGKASAN IMPORT
    # =========================================================
    import_summary = {
        "total": len(monthly_imports),
        "actual": sum(
            1 for row in monthly_imports
            if str(get_value(row, "jenis", "type", default="")).upper() == "ACTUAL"
        ),
        "plan": sum(
            1 for row in monthly_imports
            if str(get_value(row, "jenis", "type", default="")).upper() == "PLAN"
        ),
        "loading": sum(
            1 for row in monthly_imports
            if str(get_value(row, "jenis", "type", default="")).upper() == "LOADING"
        ),
        "jam": sum(
            1 for row in monthly_imports
            if str(get_value(row, "jenis", "type", default="")).upper() == "JAM"
        ),
    }

    # =========================================================
    # 15. RETURN DASHBOARD
    # =========================================================
    return {
        "tanggal": target_date,
        "kpi": kpi,
        "chiefs": chiefs,
        "lines": lines_from_db,
        "weekly": weekly_rows,

        "weekly_summary": {
            "plan_to_date": weekly_payload.get(
                "plan_to_date", 0
            ),
            "actual_to_date": weekly_payload.get(
                "actual_to_date", 0
            ),
            "variance_to_date": weekly_payload.get(
                "variance_to_date", 0
            ),
            "source_label": weekly_payload.get(
                "source_label", ""
            ),
        },

        "trend": trend,
        "hourly_variance": hourly_variance,
        "schedules": list(schedules.values()),
        "hourly": hourly,
        "imported_rows": daily_imports,
        "monthly_imported_rows": monthly_imports,
        "import_summary": import_summary,
        "updated_at": raw_updated,

        "updated_at_label": (
            _format_updated_at(raw_updated)
            if raw_updated else "-"
        ),
    }

@app.route("/")
def index():
    return redirect(url_for("dashboard"))


@app.route("/dashboard")
def dashboard():
    tanggal = _normalize_date(
        request.args.get("tanggal")
    )

    payload = build_live_pulse_payload(tanggal)

    return render_template(
        "dashboard.html",
        tanggal=tanggal,
        tanggal_label=_format_date_label(tanggal),
        payload=payload,
        data=payload,
        kpi=payload.get("kpi", {}),
        weekly=payload.get("weekly", []),
        lines=payload.get("lines", []),
        trend=payload.get("trend", []),
        chiefs=payload.get("chiefs", []),
        hourly_variance=payload.get("hourly_variance", []),
    )


# =========================================================
# ROUTE LOGIN
# =========================================================

@app.route("/login", methods=["GET", "POST"])
def login():
    next_url = (
        request.values.get("next")
        or session.get("next_url")
    )

    if request.method == "POST":
        email = (request.form.get("email") or "").strip().lower()
        password = request.form.get("password") or ""

        user, err = _get_user_by_email(email)

        if err:
            flash(_db_error_message(), "error")
            return render_template(
                "login.html",
                email=email,
                next_url=next_url
            )

        if not user or not check_password_hash(
            user["password_hash"], password
        ):
            flash("Email atau password salah.", "error")
            return render_template(
                "login.html",
                email=email,
                next_url=next_url
            )

        session.permanent = True
        session["user_email"] = user["email"]
        session["user_role"] = user.get("role", "user")

        session.pop("next_url", None)

        if next_url and _is_safe_url(next_url):
            return redirect(next_url)

        return redirect(url_for("dashboard"))

    if next_url and _is_safe_url(next_url):
        session["next_url"] = next_url

    return render_template(
        "login.html",
        next_url=next_url
    )


# =========================================================
# ROUTE ADMIN MONITORING
# =========================================================

@app.route("/admin/live-pulse")
@role_required("admin", "supervisor")
def admin_live_pulse():
    tanggal = _normalize_date(request.args.get("tanggal"))
    payload = build_live_pulse_payload(tanggal)

    return render_template(
        "admin_live_pulse.html",
        tanggal=tanggal,
        tanggal_label=_format_date_label(tanggal),
        payload=payload,
    )


# =========================================================
# ROUTE PUBLIC LIVE PULSE
# =========================================================

@app.route("/live-pulse")
def live_pulse():
    tanggal = _normalize_date(request.args.get("tanggal"))
    payload = build_live_pulse_payload(tanggal)

    return render_template(
        "live_pulse.html",
        tanggal=tanggal,
        tanggal_label=_format_date_label(tanggal),
        payload=payload,
    )

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/input", methods=["GET", "POST"])
@login_required_for_input
def input_page():
    tanggal = _normalize_date(request.values.get("tanggal"))
    if request.method == "POST":
        line_code = (request.form.get("line_code") or "").strip().upper()
        shift = (request.form.get("shift") or "SHIFT A").strip().upper()
        buyer_style = (request.form.get("buyer_style") or "").strip()
        daily_plan = _num(request.form.get("daily_plan"), 0)
        work_plan = _num(request.form.get("work_plan"), 0)
        working_min = int(_num(request.form.get("working_min"), 480))
        start_time = (request.form.get("start_time") or "07:00").strip()
        jam_ke = max(1, int(_num(request.form.get("jam_ke"), 1)))
        actual_pcs = _num(request.form.get("actual_pcs"), 0)
        now_str = datetime.now(WIB).strftime("%Y-%m-%d %H:%M:%S")

        schedule = {
            "tanggal": tanggal,
            "line_code": line_code,
            "shift": shift,
            "buyer_style": buyer_style,
            "daily_plan": daily_plan,
            "work_plan": work_plan,
            "working_min": working_min,
            "start_time": start_time,
            "updated_at": now_str,
        }
        hourly_entry = {
            "tanggal": tanggal,
            "line_code": line_code,
            "shift": shift,
            "jam_ke": jam_ke,
            "work_plan": work_plan,
            "actual_pcs": actual_pcs,
            "updated_at": now_str,
        }

        saved_db = _save_pulse_to_db(schedule, hourly_entry) if line_code else False

        if saved_db:
            flash("Data berhasil disimpan ke database.", "success")
        elif IS_VERCEL:
            flash(
                "Data belum tersimpan. Periksa koneksi DATABASE_URL dan tabel Supabase.",
                "error",
            )
        else:
            store = _load_pulse_store()
            if line_code:
                store.setdefault("schedules", {})[_norm_key(line_code, shift)] = schedule
                store.setdefault("hourly", []).append(hourly_entry)
                store["updated_at"] = now_str
                _save_pulse_store(store)
            flash("Data tersimpan ke cache lokal (DB tidak tersedia).", "success")
        return redirect(url_for("live_pulse", tanggal=tanggal))
    payload = build_live_pulse_payload(tanggal)
    return render_template("input.html", tanggal=tanggal, payload=payload)

IMPORTED_PERF_PATH = (
    Path("/tmp/imported_performance.json")
    if IS_VERCEL
    else Path(app.instance_path) / "imported_performance.json"
)



def _load_imported_perf_by_date(tanggal: str) -> list[dict]:
    """
    Mengambil data hasil upload Excel dari database.

    Mendukung:
    - MySQL
    - PostgreSQL / Supabase

    Data:
    - PLAN
    - ACTUAL
    - LOADING
    - JAM
    """

    conn = None

    try:
        tgl = _normalize_date(tanggal)

        if not tgl:
            return []

        conn = get_db_conn()

        with conn.cursor() as cur:

            cur.execute(
                """
                SELECT
                    tanggal,
                    jenis,
                    line_code,
                    chief,
                    nilai,
                    keterangan,
                    data_by,
                    updated_at
                FROM d2_imported_performance
                WHERE tanggal = %s
                ORDER BY line_code, jenis
                """,
                (tgl,)
            )

            rows = cur.fetchall()

            if not rows:
                return []

            # ==========================================
            # KONVERSI HASIL QUERY MENJADI DICTIONARY
            # ==========================================
            result = []

            for row in rows:

                if isinstance(row, dict):
                    item = dict(row)

                else:
                    columns = [
                        column[0]
                        for column in cur.description
                    ]

                    item = dict(zip(columns, row))

                # ======================================
                # NORMALISASI FORMAT DATA
                # ======================================
                result.append({
                    "tanggal": str(item.get("tanggal") or tgl)[:10],
                    "jenis": str(item.get("jenis") or "").strip().upper(),
                    "line": str(item.get("line_code") or "").strip(),
                    "line_code": str(item.get("line_code") or "").strip(),
                    "chief": item.get("chief") or "",
                    "nilai": _num(item.get("nilai"), 0),
                    "keterangan": item.get("keterangan") or "",
                    "by": item.get("data_by") or "",
                    "updated_at": item.get("updated_at") or "",
                })

            return result

    except Exception:
        app.logger.exception(
            "Gagal mengambil imported performance tanggal %s",
            tanggal
        )
        return []

    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass

@app.route("/input-harian", methods=["GET", "POST"])
@role_required("admin", "supervisor")
def input_harian():
    data = load_excel_dashboard()

    allowed_jenis = {"ACTUAL", "LOADING", "JAM", "PLAN"}
    skip_keywords = (
        "TOTAL",
        "SUBTOTAL",
        "GRAND",
        "MTD",
        "REKAP",
        "SUMMARY",
        "RATA",
        "AVG",
        "AVERAGE",
        "JUMLAH",
    )

    def parse_number(value):
        if value is None or str(value).strip() == "":
            return None

        if isinstance(value, (int, float)):
            return float(value)

        text = str(value).strip().replace(" ", "")

        if "," in text and "." in text:
            if text.rfind(",") > text.rfind("."):
                text = text.replace(".", "").replace(",", ".")
            else:
                text = text.replace(",", "")
        elif "," in text:
            text = text.replace(",", ".")

        try:
            return float(text)
        except (ValueError, TypeError):
            return None

    def parse_performance_excel(workbook):
        sheet_mapping = {
            "INPUT_ACTUAL": "ACTUAL",
            "INPUT_LOADING": "LOADING",
            "INPUT_JAM": "JAM",
            "INPUT_PLAN": "PLAN",
        }

        imported_rows = []

        missing_sheets = [
            name for name in sheet_mapping
            if name not in workbook.sheetnames
        ]

        if missing_sheets:
            raise ValueError(
                "Sheet Excel tidak ditemukan: "
                + ", ".join(missing_sheets)
            )

        for sheet_name, jenis in sheet_mapping.items():
            ws = workbook[sheet_name]

            if str(ws.cell(5, 2).value or "").strip().upper() != "TANGGAL":
                raise ValueError(
                    f"Header tanggal pada sheet {sheet_name} tidak sesuai."
                )

            # E sampai U = 17 kolom Line.
            # V adalah LINE TERINPUT, tidak boleh diimpor.
            line_columns = {}

            for col in range(5, 22):
                line_value = ws.cell(5, col).value
                chief_value = ws.cell(4, col).value

                if line_value is None:
                    continue

                line = str(line_value).strip().upper()
                chief = str(chief_value or "").strip()

                if not line or line.startswith("LINE "):
                    continue

                if any(k in line for k in skip_keywords):
                    continue

                line_columns[col] = {
                    "line": line,
                    "chief": chief,
                }

            if not line_columns:
                raise ValueError(
                    f"Nama Line tidak ditemukan pada sheet {sheet_name}."
                )

            for row_idx in range(6, ws.max_row + 1):
                tanggal_value = ws.cell(row_idx, 2).value

                if tanggal_value is None:
                    continue

                raw_tgl_str = str(tanggal_value).strip().upper()
                if not raw_tgl_str or any(k in raw_tgl_str for k in skip_keywords):
                    continue

                if hasattr(tanggal_value, "strftime"):
                    tanggal = tanggal_value.strftime("%Y-%m-%d")
                else:
                    tanggal = _normalize_date(raw_tgl_str)

                if not tanggal:
                    continue

                for col, line_info in line_columns.items():
                    raw_value = ws.cell(row_idx, col).value

                    # Kosong tidak diimpor, tetapi angka 0 tetap diimpor.
                    if raw_value is None or str(raw_value).strip() == "":
                        continue

                    nilai = parse_number(raw_value)

                    if nilai is None:
                        raise ValueError(
                            f"Nilai tidak valid pada sheet {sheet_name}, "
                            f"baris {row_idx}, Line {line_info['line']}."
                        )

                    imported_rows.append({
                        "tanggal": tanggal,
                        "jenis": jenis,
                        "line": line_info["line"],
                        "chief": line_info["chief"],
                        "nilai": nilai,
                        "keterangan": f"Import dari sheet {sheet_name}",
                        "by": session.get("user_email"),
                    })

        if not imported_rows:
            raise ValueError(
                "Tidak ditemukan data produksi pada empat sheet INPUT."
            )

        return imported_rows

    if request.method == "POST":
        # Default replace_master agar upload Excel tidak menumpuk data lama/dummy
        mode = (
            request.form.get("mode") or "replace_master"
        ).strip().lower()

        if mode not in {"merge", "replace_master"}:
            mode = "replace_master"

        excel_file = (
            request.files.get("excel_file")
            or request.files.get("file")
        )

        # ==========================================
        # UPLOAD EXCEL
        # ==========================================
        if excel_file and excel_file.filename:
            if not excel_file.filename.lower().endswith(".xlsx"):
                flash("Format file harus .xlsx.", "error")
                return redirect(url_for("input_harian"))

            try:
                wb = openpyxl.load_workbook(
                    excel_file.stream,
                    data_only=True,
                    read_only=True
                )

                try:
                    normalized_items = parse_performance_excel(wb)
                finally:
                    wb.close()

            except Exception as exc:
                app.logger.exception(
                    "Gagal membaca Excel Sewing Performance"
                )
                flash(f"Gagal membaca Excel: {exc}", "error")
                return redirect(url_for("input_harian"))

            try:
                sync_imported_rows_to_performance(
                    normalized_items,
                    mode=mode
                )

                drafts = session.get("input_drafts", [])

                if mode == "replace_master":
                    drafts = list(normalized_items)
                else:
                    drafts.extend(normalized_items)

                session["input_drafts"] = drafts[-200:]
                session.modified = True

                summary = {}
                for item in normalized_items:
                    jenis = item["jenis"]
                    summary[jenis] = summary.get(jenis, 0) + 1

                summary_text = ", ".join(
                    f"{jenis}: {jumlah}"
                    for jenis, jumlah in summary.items()
                )

                flash(
                    f"Upload Excel berhasil! "
                    f"{len(normalized_items)} data berhasil disimpan "
                    f"ke database. Rincian: {summary_text}.",
                    "success"
                )

                # LANGSUNG KEMBALI KE DASHBOARD
                return redirect(url_for("dashboard"))

            except Exception as exc:
                app.logger.exception(
                    "Gagal sinkronisasi Excel ke database"
                )

                flash(
                    f"Gagal sinkronisasi Excel: {exc}",
                    "error"
                )

                # Jika gagal, tetap di halaman Input Harian
                return redirect(url_for("input_harian"))

        # ==========================================
        # INPUT MANUAL
        # ==========================================
        tanggal = _normalize_date(request.form.get("tanggal"))

        jenis = (
            request.form.get("jenis") or "ACTUAL"
        ).strip().upper()

        line = (
            request.form.get("line") or ""
        ).strip().upper()

        keterangan = (
            request.form.get("keterangan") or ""
        ).strip()

        nilai_raw = (
            request.form.get("nilai") or ""
        ).strip()

        if not tanggal:
            flash("Tanggal tidak valid.", "error")
            return redirect(url_for("input_harian"))

        if not line:
            flash("Line wajib diisi.", "error")
            return redirect(url_for("input_harian"))

        if jenis not in allowed_jenis:
            flash("Jenis input tidak valid.", "error")
            return redirect(url_for("input_harian"))

        nilai = parse_number(nilai_raw)

        if nilai is None:
            flash("Nilai harus berupa angka yang valid.", "error")
            return redirect(url_for("input_harian"))

        entry = {
            "tanggal": tanggal,
            "jenis": jenis,
            "line": line,
            "chief": "",
            "nilai": nilai,
            "keterangan": keterangan,
            "by": session.get("user_email"),
        }

        try:
            sync_imported_rows_to_performance(
                [entry],
                mode="merge"
            )

            drafts = session.get("input_drafts", [])
            drafts.append(entry)
            session["input_drafts"] = drafts[-200:]
            session.modified = True

            flash(
                "Input harian berhasil disinkronkan.",
                "success"
            )

        except Exception as exc:
            app.logger.exception(
                "Gagal sinkronisasi input manual"
            )
            flash(
                f"Gagal menyinkronkan input harian: {exc}",
                "error"
            )

        return redirect(url_for("input_harian"))

    return render_template(
        "input_harian.html",
        drafts=session.get("input_drafts", []),
        lines=data.get("lines", [])
    )

def sync_imported_rows_to_performance(imported_items, mode="replace_master"):
    """
    Sinkronisasi hasil upload Excel ke d2_imported_performance.

    Optimasi:
    - Normalisasi data satu kali.
    - Tidak menulis JSON.
    - Tidak memanggil _save_pulse_to_db() berulang kali.
    - Menggunakan batch executemany().
    - Satu koneksi dan satu transaksi database.
    - Mendukung MySQL dan PostgreSQL / Supabase.
    """

    if not imported_items:
        return 0

    if mode not in {"merge", "replace_master"}:
        mode = "replace_master"

    now_str = datetime.now(WIB).strftime("%Y-%m-%d %H:%M:%S")

    # ==========================================
    # 1. NORMALISASI DAN VALIDASI DATA
    # ==========================================
    normalized = {}

    for item in imported_items:

        tanggal = _normalize_date(item.get("tanggal"))

        line = str(
            item.get("line") or item.get("line_code") or ""
        ).strip().upper()

        chief = str(item.get("chief") or "").strip()

        jenis = str(
            item.get("jenis") or "ACTUAL"
        ).strip().upper()

        nilai = _num(item.get("nilai"), None)

        if not tanggal:
            raise ValueError("Tanggal data tidak valid.")

        if not line:
            raise ValueError("Nama Line tidak boleh kosong.")

        if jenis not in {"PLAN", "ACTUAL", "LOADING", "JAM"}:
            raise ValueError(
                f"Jenis data tidak dikenali: {jenis}"
            )

        if nilai is None:
            raise ValueError(
                f"Nilai tidak valid untuk Line {line}."
            )

        # Satu data untuk setiap tanggal + jenis + line.
        # Jika ada duplikat, data terakhir yang digunakan.
        key = (tanggal, jenis, line)

        normalized[key] = {
            "tanggal": tanggal,
            "jenis": jenis,
            "line_code": line,
            "chief": chief,
            "nilai": float(nilai),
            "keterangan": str(item.get("keterangan") or ""),
            "data_by": str(item.get("by") or ""),
            "updated_at": now_str,
        }

    rows = list(normalized.values())

    if not rows:
        return 0

    # ==========================================
    # 2. SIAPKAN KONEKSI DATABASE
    # ==========================================
    conn = None

    try:
        conn = get_db_conn()

        # ==========================================
        # 2A. DIAGNOSIS KONEKSI DATABASE
        # ==========================================
        if USE_POSTGRES:
            with conn.cursor() as cur:
                cur.execute("""
                    SELECT
                        current_database() AS database_name,
                        current_schema() AS schema_name,
                        current_user AS database_user,
                        current_setting('search_path') AS search_path,
                        to_regclass(
                            'public.d2_imported_performance'
                        ) AS imported_table
                """)

                db_info = cur.fetchone()

                app.logger.warning(
                    "DATABASE DIAGNOSIS: %s",
                    db_info
                )

        # ==========================================
        # 2B. PASANGAN TANGGAL + JENIS
        # ==========================================
        date_types = sorted({
            (row["tanggal"], row["jenis"])
            for row in rows
        })

        # ==========================================
        # 3. SQL UPSERT
        # ==========================================
        if USE_POSTGRES:

            upsert_sql = """
                INSERT INTO public.d2_imported_performance (
                    tanggal,
                    jenis,
                    line_code,
                    chief,
                    nilai,
                    keterangan,
                    data_by,
                    updated_at
                )
                VALUES (
                    %(tanggal)s,
                    %(jenis)s,
                    %(line_code)s,
                    %(chief)s,
                    %(nilai)s,
                    %(keterangan)s,
                    %(data_by)s,
                    %(updated_at)s
                )
                ON CONFLICT (tanggal, jenis, line_code)
                DO UPDATE SET
                    chief = EXCLUDED.chief,
                    nilai = EXCLUDED.nilai,
                    keterangan = EXCLUDED.keterangan,
                    data_by = EXCLUDED.data_by,
                    updated_at = EXCLUDED.updated_at
            """

        else:

            upsert_sql = """
                INSERT INTO d2_imported_performance (
                    tanggal,
                    jenis,
                    line_code,
                    chief,
                    nilai,
                    keterangan,
                    data_by,
                    updated_at
                )
                VALUES (
                    %(tanggal)s,
                    %(jenis)s,
                    %(line_code)s,
                    %(chief)s,
                    %(nilai)s,
                    %(keterangan)s,
                    %(data_by)s,
                    %(updated_at)s
                )
                ON DUPLICATE KEY UPDATE
                    chief = VALUES(chief),
                    nilai = VALUES(nilai),
                    keterangan = VALUES(keterangan),
                    data_by = VALUES(data_by),
                    updated_at = VALUES(updated_at)
            """
        # ==========================================
        # 4. SIMPAN DALAM SATU TRANSAKSI
        # ==========================================
        with conn.cursor() as cur:

            # Mode replace_master:
            # Menghapus data lama hanya untuk tanggal
            # dan jenis yang terdapat dalam file upload.
            if mode == "replace_master":

                if USE_POSTGRES:
                    delete_sql = """
                        DELETE FROM public.d2_imported_performance
                        WHERE tanggal = %s
                        AND jenis = %s
                    """
                else:
                    delete_sql = """
                        DELETE FROM d2_imported_performance
                        WHERE tanggal = %s
                        AND jenis = %s
                    """
                for tanggal, jenis in date_types:
                    cur.execute(
                        delete_sql,
                        (tanggal, jenis)
                    )

            # ======================================
            # 5. BATCH INSERT
            # ======================================
            batch_size = 500

            for start in range(0, len(rows), batch_size):

                batch = rows[start:start + batch_size]

                cur.executemany(
                    upsert_sql,
                    batch
                )

        # ==========================================
        # 6. COMMIT
        # ==========================================
        conn.commit()

        # ==========================================
        # 7. BERSIHKAN CACHE
        # ==========================================
        for fn_name in (
            "load_excel_dashboard",
            "load_weekly_performance_payload",
        ):
            fn = globals().get(fn_name)

            if fn and hasattr(fn, "cache_clear"):
                fn.cache_clear()

        app.logger.info(
            "Performance sync berhasil: mode=%s, "
            "total=%s baris, database=%s",
            mode,
            len(rows),
            "PostgreSQL" if USE_POSTGRES else "MySQL",
        )

        return len(rows)

    except Exception:
        if conn:
            try:
                conn.rollback()
            except Exception:
                pass

        app.logger.exception(
            "Gagal sinkronisasi imported performance."
        )

        raise

    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass

@app.route("/kontak", methods=["GET", "POST"])
def kontak():
    if request.method == "POST":
        pesan = request.form.get("pesan", "").strip()
        if not pesan:
            flash("Pesan tidak boleh kosong.", "error")
            return redirect(url_for("kontak"))
        flash("Pesan berhasil dikirim.", "success")
        return redirect(url_for("dashboard"))
    return render_template("kontak.html")


# ======================== WEEK SHIPMENT ========================

DEFAULT_WEEKLY_SHIPMENT = {
    "w": [
        {"sew": [0, 0], "tra": [0, 0], "pol": [0, 0], "shp": [0, 0]},
        {"sew": [0, 0], "tra": [0, 0], "pol": [0, 0], "shp": [0, 0]},
        {"sew": [0, 0], "tra": [0, 0], "pol": [0, 0], "shp": [0, 0]},
        {"sew": [0, 0], "tra": [0, 0], "pol": [0, 0], "shp": [0, 0]},
        {"sew": [0, 0], "tra": [0, 0], "pol": [0, 0], "shp": [0, 0]},
    ],
    "lim": [0, 0, 0],
    "upd": "",
}


def _ws_history_table() -> str:
    return "public.weekly_shipment_history" if USE_POSTGRES else "weekly_shipment_history"


def _format_ws_date(dt_val, date_only: bool = True) -> str:
    if not dt_val:
        return ""
    fmt = "%d %b %Y" if date_only else "%d %b %Y %H:%M WIB"
    if hasattr(dt_val, "astimezone"):
        dt = dt_val.astimezone(WIB) if getattr(dt_val, "tzinfo", None) else dt_val
        return dt.strftime(fmt)
    return str(dt_val)[:11].strip()


def _is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v >= 0


def _normalize_payload(payload) -> dict | None:
    if not isinstance(payload, dict):
        return None
    weeks = payload.get("w")
    limits = payload.get("lim")
    if not isinstance(weeks, list) or len(weeks) != 5:
        return None
    if not isinstance(limits, list) or len(limits) != 3:
        return None

    keys = ("sew", "tra", "pol", "shp")
    norm_weeks = []
    for week in weeks:
        if not isinstance(week, dict):
            return None
        row = {}
        for k in keys:
            pair = week.get(k)
            if not isinstance(pair, list) or len(pair) != 2:
                return None
            if not (_is_number(pair[0]) and _is_number(pair[1])):
                return None
            row[k] = [round(pair[0], 2), round(pair[1], 2)]
        norm_weeks.append(row)

    if not all(_is_number(v) for v in limits):
        return None

    upd_raw = str(payload.get("upd") or "").strip()
    upd = upd_raw[:80] if upd_raw else datetime.now(WIB).strftime("%d %b %Y")

    return {
        "w": norm_weeks,
        "lim": [round(v, 2) for v in limits],
        "upd": upd,
    }


def _ensure_weekly_shipment_tables(conn) -> None:
    with conn.cursor() as cur:
        if USE_POSTGRES:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS public.weekly_shipment_state (
                    id INTEGER PRIMARY KEY,
                    payload_json TEXT NOT NULL,
                    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS public.weekly_shipment_history (
                    id BIGSERIAL PRIMARY KEY,
                    state_id INTEGER NOT NULL DEFAULT 1,
                    label TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
            cur.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_ws_history_state_created
                ON public.weekly_shipment_history (state_id, created_at DESC)
                """
            )
        else:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS weekly_shipment_state (
                    id INT PRIMARY KEY,
                    payload_json LONGTEXT NOT NULL,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
                )
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS weekly_shipment_history (
                    id BIGINT AUTO_INCREMENT PRIMARY KEY,
                    state_id INT NOT NULL DEFAULT 1,
                    label VARCHAR(120) NOT NULL,
                    payload_json LONGTEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    INDEX idx_ws_history_state_created (state_id, created_at)
                )
                """
            )
    conn.commit()


def _load_weekly_shipment_state() -> dict | None:
    conn = get_db_conn()
    try:
        _ensure_weekly_shipment_tables(conn)
        with conn.cursor() as cur:
            cur.execute("SELECT payload_json FROM weekly_shipment_state WHERE id = 1")
            row = cur.fetchone()
        conn.commit()
        if not row:
            return None
        raw = row["payload_json"] if isinstance(row, dict) else row[0]
        data = json.loads(raw) if isinstance(raw, str) else raw
        return _normalize_payload(data)
    finally:
        conn.close()


def _save_weekly_shipment_state(payload: dict, record_history: bool = True) -> None:
    conn = get_db_conn()
    try:
        _ensure_weekly_shipment_tables(conn)
        serialized = json.dumps(payload, ensure_ascii=False)
        hist_tbl = _ws_history_table()
        with conn.cursor() as cur:
            if USE_POSTGRES:
                cur.execute(
                    """
                    INSERT INTO public.weekly_shipment_state (id, payload_json)
                    VALUES (1, %s)
                    ON CONFLICT (id) DO UPDATE SET
                        payload_json = EXCLUDED.payload_json
                    """,
                    (serialized,),
                )
            else:
                cur.execute(
                    """
                    INSERT INTO weekly_shipment_state (id, payload_json)
                    VALUES (1, %s)
                    ON DUPLICATE KEY UPDATE payload_json = VALUES(payload_json)
                    """,
                    (serialized,),
                )

            if record_history:
                cur.execute(
                    f"""
                    INSERT INTO {hist_tbl} (state_id, label, payload_json)
                    VALUES (%s, %s, %s)
                    """,
                    (1, payload["upd"], serialized),
                )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


@app.route("/weekly-shipment")
def weekly_shipment():
    tanggal = _normalize_date(request.args.get("tanggal"))
    payload = build_live_pulse_payload(tanggal)
    return render_template(
        "weekly_shipment.html",
        tanggal=tanggal,
        tanggal_label=_format_date_label(tanggal),
        payload=payload,
    )


@app.route("/api/weekly-shipment", methods=["GET", "POST"])
def api_weekly_shipment():
    if request.method == "GET":
        try:
            data = _load_weekly_shipment_state()
            if data is not None:
                return jsonify(data), 200
        except Exception as exc:
            app.logger.warning("Weekly shipment GET fallback to default: %s", exc)
        return jsonify(DEFAULT_WEEKLY_SHIPMENT), 200

    raw_payload = request.get_json(silent=True)
    normalized = _normalize_payload(raw_payload)
    if normalized is None:
        return (
            jsonify({"error": "Payload tidak valid. Pastikan w (5 minggu) dan lim (3 batas) >= 0."}),
            400,
        )

    try:
        _save_weekly_shipment_state(normalized, record_history=True)
    except Exception as exc:
        app.logger.exception("Weekly shipment POST failed")
        return jsonify({"error": f"{_db_error_message()} ({exc})"}), 500

    return jsonify({"status": "ok", "data": normalized}), 200


@app.get("/api/weekly-shipment/history")
def api_weekly_shipment_history():
    conn = get_db_conn()
    try:
        _ensure_weekly_shipment_tables(conn)
        hist_tbl = _ws_history_table()
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT id, label, created_at
                FROM {hist_tbl}
                WHERE state_id = %s
                ORDER BY created_at DESC, id DESC
                LIMIT 30
                """,
                (1,),
            )
            rows = cur.fetchall()
        conn.commit()
    finally:
        conn.close()

    items = []
    for r in rows:
        hist_id = r["id"] if isinstance(r, dict) else r[0]
        label = r["label"] if isinstance(r, dict) else r[1]
        created = r["created_at"] if isinstance(r, dict) else r[2]
        items.append({
            "id": hist_id,
            "label": label,
            "created_at": _format_ws_date(created, date_only=True),
        })
    return jsonify({"items": items}), 200


@app.get("/api/weekly-shipment/history/<int:hist_id>")
def api_weekly_shipment_history_detail(hist_id: int):
    conn = get_db_conn()
    try:
        _ensure_weekly_shipment_tables(conn)
        hist_tbl = _ws_history_table()
        with conn.cursor() as cur:
            cur.execute(
                f"""
                SELECT id, label, payload_json, created_at
                FROM {hist_tbl}
                WHERE id = %s AND state_id = %s
                """,
                (hist_id, 1),
            )
            row = cur.fetchone()
        conn.commit()
    finally:
        conn.close()

    if not row:
        return jsonify({"error": "Histori tidak ditemukan."}), 404

    hist_id_val = row["id"] if isinstance(row, dict) else row[0]
    label = row["label"] if isinstance(row, dict) else row[1]
    raw_json = row["payload_json"] if isinstance(row, dict) else row[2]
    created = row["created_at"] if isinstance(row, dict) else row[3]

    parsed = json.loads(raw_json) if isinstance(raw_json, str) else raw_json
    normalized = _normalize_payload(parsed)
    if normalized is None:
        return jsonify({"error": "Data histori korup."}), 500

    return jsonify({
        "id": hist_id_val,
        "label": label,
        "payload": normalized,
        "created_at": _format_ws_date(created, date_only=True),
    }), 200


@app.route("/weekly-performance")
def weekly_performance():
    month_label = (request.args.get("month") or "December 2026").strip()
    department = (request.args.get("department") or "Dress 2").strip()
    line_code = (request.args.get("line") or "all").strip().lower()
    view_mode = (request.args.get("view") or "weekly").strip().lower()
    perf = load_weekly_performance_payload(month_label, department, line_code, view_mode)
    return render_template("weekly_performance.html", perf=perf)


@app.route("/api/weekly-performance")
def api_weekly_performance():
    month_label = request.args.get("month", "December 2026")
    department = request.args.get("department", "Dress 2")
    line_code = request.args.get("line", "all")
    view_mode = request.args.get("view", "weekly")

    payload = load_weekly_performance_payload(
        month_label, department, line_code, view_mode
    )
    resp = make_response(jsonify(payload))
    resp.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return resp


def load_weekly_performance_payload(
    month_label="December 2026",
    department="Dress 2",
    line_code="all",
    view_mode="weekly"
):
    """
    Membentuk payload untuk halaman Weekly Performance.

    Sumber data:
    - WEEKLY: data plan mingguan, start up, running, off.
    - TREND: data plan dan actual harian.

    Catatan:
    Data yang tersedia dari load_excel_dashboard() belum
    memiliki actual mingguan per department dan line.
    """

    # ==================================================
    # 1. AMBIL DATA DASHBOARD
    # ==================================================
    dashboard = load_excel_dashboard() or {}

    weekly_data = dashboard.get("weekly", []) or []
    trend_data = dashboard.get("trend", []) or []
    lines_data = dashboard.get("lines", []) or []
    kpi_data = dashboard.get("kpi", {}) or {}

    # ==================================================
    # 2. NORMALISASI FILTER
    # ==================================================
    month_label = str(month_label or "December 2026").strip()
    department = str(department or "Dress 2").strip()
    line_code = str(line_code or "all").strip().lower()
    view_mode = str(view_mode or "weekly").strip().lower()

    if view_mode not in ("weekly", "daily"):
        view_mode = "weekly"

    # ==================================================
    # 3. FILTER LINE
    # ==================================================
    if line_code != "all":
        lines_data = [
            item for item in lines_data
            if str(item.get("line", "")).strip().lower() == line_code
        ]

    # ==================================================
    # 4. NORMALISASI ANGKA
    # ==================================================
    def safe_number(value, default=0):
        try:
            if value is None or str(value).strip() == "":
                return default

            return float(value)

        except (TypeError, ValueError, OverflowError):
            return default

    # ==================================================
    # 5. SUSUN DATA WEEKLY
    # ==================================================
    weekly = []

    total_plan = 0
    total_start_up = 0
    total_running = 0
    total_off = 0

    for item in weekly_data:
        plan = safe_number(item.get("plan_week"))
        start_up = safe_number(item.get("start_up"))
        running = safe_number(item.get("running"))
        off = safe_number(item.get("off"))

        total_plan += plan
        total_start_up += start_up
        total_running += running
        total_off += off

        weekly.append({
            "week": item.get("week", "-"),
            "tgl_mulai": item.get("tgl_mulai", ""),
            "tgl_akhir": item.get("tgl_akhir", ""),
            "plan": plan,
            "plan_week": plan,
            "actual": 0,
            "achievement": 0,
            "variance": 0,
            "start_up": start_up,
            "running": running,
            "off": off,
        })

    # ==================================================
    # 6. SUSUN DATA TREND / DAILY
    # ==================================================
    daily = []

    total_daily_plan = 0
    total_daily_actual = 0

    for item in trend_data:
        plan = safe_number(item.get("plan"))
        actual_value = item.get("actual")

        actual = (
            safe_number(actual_value)
            if actual_value is not None
            else None
        )

        total_daily_plan += plan

        if actual is not None:
            total_daily_actual += actual

        daily.append({
            "tgl": item.get("tgl", 0),
            "plan": plan,
            "actual": actual,
            "variance": (
                actual - plan
                if actual is not None
                else 0
            ),
            "achievement": (
                actual / plan * 100
                if actual is not None and plan > 0
                else 0
            ),
        })

    # ==================================================
    # 7. HITUNG KPI
    # ==================================================
    if view_mode == "daily":
        plan_total = total_daily_plan
        actual_total = total_daily_actual
    else:
        plan_total = total_plan
        actual_total = 0

    variance_total = actual_total - plan_total

    achievement_total = (
        actual_total / plan_total * 100
        if plan_total > 0
        else 0
    )

    # ==================================================
    # 8. SUSUN DATA GRAFIK
    # ==================================================
    chart_labels = []
    chart_plan = []
    chart_actual = []

    if view_mode == "daily":
        for item in daily:
            chart_labels.append(str(item["tgl"]))
            chart_plan.append(item["plan"])
            chart_actual.append(item["actual"] or 0)

    else:
        for item in weekly:
            chart_labels.append(str(item["week"]))
            chart_plan.append(item["plan"])
            chart_actual.append(item["actual"])

    # ==================================================
    # 9. HASIL AKHIR
    # ==================================================
    return {
        "month": month_label,
        "month_label": month_label,
        "department": department,
        "line": line_code,
        "view": view_mode,
        "view_mode": view_mode,

        "kpi": {
            "plan": plan_total,
            "actual": actual_total,
            "variance": variance_total,
            "achievement": achievement_total,
            "plan_total": plan_total,
            "actual_total": actual_total,
            "variance_total": variance_total,
            "achievement_total": achievement_total,
        },

        "weekly": weekly,
        "daily": daily,
        "trend": daily,

        "chart": {
            "labels": chart_labels,
            "plan": chart_plan,
            "actual": chart_actual,
        },

        "lines": lines_data,

        "summary": {
            "total_week": len(weekly),
            "total_day": len(daily),
            "total_start_up": total_start_up,
            "total_running": total_running,
            "total_off": total_off,
        },

        "dashboard_kpi": kpi_data,
    }


@app.route("/api/live-pulse")
def api_live_pulse():
    tanggal = _normalize_date(request.args.get("tanggal"))
    return jsonify(build_live_pulse_payload(tanggal))


# ======================== OT MONITORING ========================

OT_UPLOAD_DIR = (
    Path("/tmp/ot")
    if IS_VERCEL
    else Path(__file__).resolve().parent / "uploads" / "ot"
)
OT_ACTIVE_FILE = OT_UPLOAD_DIR / "ot_calc_active.xlsx"

OT_DEFAULT_SECTIONS = [
    {"name": "CUTTING UG 3", "plan": 4898, "actual": 4982},
    {"name": "ERP UG 2", "plan": 34, "actual": 97},
    {"name": "FINISHING UG 3", "plan": 5794, "actual": 6042},
    {"name": "MEKANIK UG 3", "plan": 276, "actual": 260},
    {"name": "PLANNING UG 2", "plan": 862, "actual": 848},
    {"name": "QC DRESS 2 UNG", "plan": 6465, "actual": 4502},
    {"name": "SAMPLE UG 3", "plan": 6402, "actual": 3656},
    {"name": "SEWING UG 3", "plan": 51265, "actual": 45489},
    {"name": "WASHING UG 3", "plan": 517, "actual": 867},
    {"name": "W.STUDY/I.E UG 2", "plan": 414, "actual": 463},
]

OT_DEFAULT_WEEKLY = [
    {"label": "W1", "budget": "22.526", "actual": "18.340", "budget_pct": 83, "actual_pct": 68, "variance": "-4.286"},
    {"label": "W2", "budget": "27.151", "actual": "22.697", "budget_pct": 100, "actual_pct": 84, "variance": "-4.454"},
    {"label": "W3", "budget": "27.151", "actual": "25.171", "budget_pct": 100, "actual_pct": 93, "variance": "-980"},
    {"label": "W4", "budget": "0", "actual": "0", "budget_pct": 0, "actual_pct": 0, "variance": None},
    {"label": "W5", "budget": "0", "actual": "0", "budget_pct": 0, "actual_pct": 0, "variance": None},
]


def _fmt_id_num(value: float, signed: bool = False, decimals: int = 0) -> str:
    fmt = f"{{:{'+' if signed else ''},.{decimals}f}}"
    return fmt.format(value).replace(",", "X").replace(".", ",").replace("X", ".")


def _parse_ot_excel(xlsx_path: Path):
    wb = load_workbook(xlsx_path, data_only=True)
    try:
        sections = []
        if "Sections" in wb.sheetnames:
            ws = wb["Sections"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                name = str(row[0]).strip()
                plan = float(row[1] or 0) if len(row) > 1 else 0.0
                actual = float(row[2] or 0) if len(row) > 2 else 0.0
                sections.append({"name": name, "plan": plan, "actual": actual})

        weekly_raw = []
        if "Weekly" in wb.sheetnames:
            ws_w = wb["Weekly"]
            for row in ws_w.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                label = str(row[0]).strip()
                budget = float(row[1] or 0) if len(row) > 1 else 0.0
                actual = float(row[2] or 0) if len(row) > 2 else 0.0
                var_val = row[3] if len(row) > 3 else None
                weekly_raw.append((label, budget, actual, var_val))

        meta = {}
        if "Summary" in wb.sheetnames:
            ws_s = wb["Summary"]
            for row in ws_s.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                key = str(row[0]).strip().lower()
                meta[key] = row[1] if len(row) > 1 else ""

        return sections, weekly_raw, meta
    finally:
        wb.close()


def _build_weekly_payload(weekly_raw):
    if not weekly_raw:
        return OT_DEFAULT_WEEKLY

    max_val = max(
        [b for _, b, _, _ in weekly_raw] + [a for _, _, a, _ in weekly_raw] + [1.0]
    )
    payload = []
    for label, budget, actual, var_val in weekly_raw:
        if var_val is None or str(var_val).strip() == "":
            var_text = None
        else:
            try:
                var_text = _fmt_id_num(float(var_val), signed=True)
            except (TypeError, ValueError):
                var_text = str(var_val).strip()

        payload.append({
            "label": label,
            "budget": _fmt_id_num(budget),
            "actual": _fmt_id_num(actual),
            "budget_pct": round(budget / max_val * 100, 1) if max_val else 0,
            "actual_pct": round(actual / max_val * 100, 1) if max_val else 0,
            "variance": var_text,
        })
    return payload


@app.route("/ot-monitoring/upload", methods=["POST"])
def ot_upload_excel():
    period = request.form.get("period", "Desember 2026")
    file = request.files.get("file")

    if not file or not file.filename:
        flash("Pilih file Excel (.xlsx) terlebih dahulu.", "error")
        return redirect(url_for("ot_monitoring", period=period))

    filename = secure_filename(file.filename)
    if not filename.lower().endswith(".xlsx"):
        flash("Hanya file berformat .xlsx yang didukung.", "error")
        return redirect(url_for("ot_monitoring", period=period))

    OT_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    file.save(OT_ACTIVE_FILE)

    try:
        sections, _, _ = _parse_ot_excel(OT_ACTIVE_FILE)
        if not sections:
            flash("File terupload, tetapi sheet 'Sections' kosong atau tidak ditemukan.", "error")
        else:
            flash(f"File {filename} berhasil diproses ({len(sections)} section).", "success")
    except Exception as exc:
        flash(f"Gagal membaca Excel: {exc}", "error")

    return redirect(url_for("ot_monitoring", period=period))


@app.route("/ot-monitoring")
def ot_monitoring():
    selected_period = request.args.get("period", "Desember 2026")
    selected_section = request.args.get("section", "ALL")

    sections_all = OT_DEFAULT_SECTIONS
    weekly = OT_DEFAULT_WEEKLY
    last_update = "Dari file Excel 01–20 Des"
    period_note = "Periode Desember 2026, actual terakhir tgl 19. Hari kerja 17 dari 26."
    meta = {}

    if OT_ACTIVE_FILE.exists():
        try:
            parsed_sections, parsed_weekly, parsed_meta = _parse_ot_excel(OT_ACTIVE_FILE)
            if parsed_sections:
                sections_all = parsed_sections
            weekly = _build_weekly_payload(parsed_weekly)
            meta = parsed_meta
            last_update = str(meta.get("last_update") or f"File {OT_ACTIVE_FILE.name}")
            if meta.get("period_note"):
                period_note = str(meta["period_note"])
        except Exception:
            pass

    rows = (
        sections_all
        if selected_section == "ALL"
        else [r for r in sections_all if r["name"] == selected_section]
    )

    total_plan = sum(float(r["plan"] or 0) for r in rows)
    total_actual = sum(float(r["actual"] or 0) for r in rows)
    variance = total_actual - total_plan
    variance_pct = (variance / total_plan * 100) if total_plan else 0.0
    ach_pct = (total_actual / total_plan * 100) if total_plan else 0.0

    colors = [
        "#263b53", "#496b8a", "#6b8fb0", "#8faec9", "#b7cde0",
        "#36526e", "#5a7d9d", "#7ea0be", "#a2bfd8", "#1a2a3c",
    ]
    sorted_rows = sorted(rows, key=lambda x: float(x["actual"] or 0), reverse=True)
    legend = [
        {
            "name": r["name"],
            "color": colors[i % len(colors)],
            "pct": f"{(float(r['actual'] or 0) / total_actual * 100):.1f}%".replace(".", ",") if total_actual else "0,0%",
        }
        for i, r in enumerate(sorted_rows)
    ]

    formatted_sections = [
        {
            "name": r["name"],
            "plan": _fmt_id_num(float(r["plan"] or 0)),
            "actual": _fmt_id_num(float(r["actual"] or 0)),
        }
        for r in rows
    ]

    var_pct_str = f"{variance_pct:+.1f}%".replace(".", ",")
    var_str = _fmt_id_num(variance, signed=True)

    kpi = {
        "plan": _fmt_id_num(total_plan),
        "actual": _fmt_id_num(total_actual),
        "budget_month": str(meta.get("budget_month") or "117.655,3"),
        "regular": str(meta.get("regular") or "63.619,6"),
        "all_in": str(meta.get("all_in") or "3.588,4"),
        "variance": var_str,
        "variance_pct": var_pct_str,
        "cost_actual": str(meta.get("cost_actual") or "Rp 1.142.178.460"),
        "cost_budget": str(meta.get("cost_budget") or "Rp 1.307.377.814"),
    }

    top_section = sorted_rows[0] if sorted_rows else None
    top_share = (
        f"{(float(top_section['actual'] or 0) / total_actual * 100):.1f}%".replace(".", ",")
        if top_section and total_actual
        else "0,0%"
    )
    over_sections = [
        r["name"] for r in rows if float(r["actual"] or 0) > float(r["plan"] or 0)
    ]

    insights = [
        f"OT Actual {var_pct_str} terhadap Plan ({var_str} Hrs).",
        (
            f"{top_section['name']} kontribusi OT tertinggi ({top_share})."
            if top_section
            else "Belum ada data section."
        ),
        (
            "Di atas plan: " + ", ".join(over_sections) + "."
            if over_sections
            else "Tidak ada section yang melebihi plan."
        ),
        "Sisa budget 50.447 Hrs, 5.605 Hrs per hari.",
    ]

    return render_template(
        "ot_monitoring.html",
        sections=formatted_sections,
        section_options=sections_all,
        period_options=["Desember 2026"],
        selected_period=selected_period,
        selected_section=selected_section,
        last_update=last_update,
        period_note=period_note,
        kpi=kpi,
        weekly=weekly,
        legend=legend,
        total_plan=_fmt_id_num(total_plan),
        total_actual=_fmt_id_num(total_actual),
        achievement_deg=round(min(100.0, max(0.0, ach_pct)) * 1.8, 1),
        achievement_label=f"{ach_pct:.1f}%".replace(".", ","),
        status_class="status-below" if ach_pct <= 100 else ("ok" if ach_pct <= 110 else "over"),
        status_label="Below Plan" if ach_pct <= 100 else ("On Target" if ach_pct <= 110 else "Over Target"),
        insights=insights,
    )


@app.route("/health")
def health():
    return jsonify({"ok": True, "vercel": IS_VERCEL, "postgres": USE_POSTGRES})


@app.errorhandler(404)
def not_found(err):
    if request.path.startswith("/api/"):
        return make_response(jsonify({"error": "Not Found", "path": request.path}), 404)
    return make_response(f"Not Found: {request.path}", 404)


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=int(os.environ.get("PORT", "5000")))