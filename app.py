from datetime import datetime, timedelta
from functools import wraps
import json
import os
from urllib.parse import urljoin, urlparse
from zoneinfo import ZoneInfo

from flask import Flask, flash, jsonify, redirect, render_template, request, session, url_for
import openpyxl
import psycopg
from psycopg.rows import dict_row
from werkzeug.security import check_password_hash

try:
    import pymysql
    from pymysql.cursors import DictCursor
except ImportError:  # pragma: no cover
    pymysql = None
    DictCursor = None

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "dev-secret-key-ganti-di-production")
app.permanent_session_lifetime = timedelta(hours=12)

BASE_DIR = os.path.dirname(__file__)
EXCEL_PATH = os.path.join(
    BASE_DIR,
    "Copy of 1. Sewing Performance Desember (update pakai ini).xlsx",
)
STORE_PATH = os.path.join(app.instance_path, "live_pulse_store.json")
WIB = ZoneInfo("Asia/Jakarta")

DATABASE_URL = (os.environ.get("DATABASE_URL") or "").strip()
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
        return psycopg.connect(
            DATABASE_URL,
            row_factory=dict_row,
            autocommit=False,
            connect_timeout=5,
            prepare_threshold=None,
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
    if not os.path.exists(STORE_PATH):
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

        hourly = []
        for h in hourly_rows:
            hourly.append(
                {
                    "tanggal": str(h.get("tanggal") or "")[:10],
                    "line_code": str(h.get("line_code") or "").strip().upper(),
                    "shift": str(h.get("shift") or "").strip().upper(),
                    "jam_ke": int(_num(h.get("jam_ke"), 1)),
                    "work_plan": _num(h.get("work_plan"), 0),
                    "actual_pcs": _num(h.get("actual_pcs"), 0),
                    "updated_at": str(h.get("updated_at") or ""),
                }
            )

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
    try:
        conn = get_db_conn()
        try:
            with conn.cursor() as cur:
                if USE_POSTGRES:
                    cur.execute(
                        """
                        INSERT INTO d2_line_schedules
                            (tanggal, line_code, shift, buyer_style, daily_plan, work_plan, working_min, start_time, updated_at)
                        VALUES
                            (%(tanggal)s, %(line_code)s, %(shift)s, %(buyer_style)s, %(daily_plan)s, %(work_plan)s, %(working_min)s, %(start_time)s, %(updated_at)s)
                        ON CONFLICT (tanggal, line_code, shift) DO UPDATE SET
                            buyer_style = EXCLUDED.buyer_style,
                            daily_plan = EXCLUDED.daily_plan,
                            work_plan = EXCLUDED.work_plan,
                            working_min = EXCLUDED.working_min,
                            start_time = EXCLUDED.start_time,
                            updated_at = EXCLUDED.updated_at
                        RETURNING id
                        """,
                        schedule,
                    )
                    row = cur.fetchone()
                    schedule_id = row["id"] if row else None
                else:
                    cur.execute(
                        """
                        INSERT INTO d2_line_schedules
                            (tanggal, line_code, shift, buyer_style, daily_plan, work_plan, working_min, start_time, updated_at)
                        VALUES
                            (%(tanggal)s, %(line_code)s, %(shift)s, %(buyer_style)s, %(daily_plan)s, %(work_plan)s, %(working_min)s, %(start_time)s, %(updated_at)s)
                        ON DUPLICATE KEY UPDATE
                            id = LAST_INSERT_ID(id),
                            buyer_style = VALUES(buyer_style),
                            daily_plan = VALUES(daily_plan),
                            work_plan = VALUES(work_plan),
                            working_min = VALUES(working_min),
                            start_time = VALUES(start_time),
                            updated_at = VALUES(updated_at)
                        """,
                        schedule,
                    )
                    schedule_id = cur.lastrowid

                if not schedule_id:
                    cur.execute(
                        """
                        SELECT id FROM d2_line_schedules
                        WHERE tanggal = %s AND line_code = %s AND shift = %s
                        LIMIT 1
                        """,
                        (schedule["tanggal"], schedule["line_code"], schedule["shift"]),
                    )
                    row = cur.fetchone()
                    schedule_id = row["id"] if row else None

                if not schedule_id:
                    raise RuntimeError("Gagal mendapatkan schedule_id dari d2_line_schedules")

                payload_hourly = {
                    "schedule_id": schedule_id,
                    "jam_ke": hourly_entry["jam_ke"],
                    "work_plan": hourly_entry["work_plan"],
                    "actual_pcs": hourly_entry["actual_pcs"],
                    "updated_at": hourly_entry["updated_at"],
                }

                if USE_POSTGRES:
                    cur.execute(
                        """
                        INSERT INTO d2_hourly_outputs
                            (schedule_id, jam_ke, work_plan, actual_pcs, updated_at)
                        VALUES
                            (%(schedule_id)s, %(jam_ke)s, %(work_plan)s, %(actual_pcs)s, %(updated_at)s)
                        ON CONFLICT (schedule_id, jam_ke) DO UPDATE SET
                            work_plan = EXCLUDED.work_plan,
                            actual_pcs = EXCLUDED.actual_pcs,
                            updated_at = EXCLUDED.updated_at
                        """,
                        payload_hourly,
                    )
                else:
                    cur.execute(
                        """
                        INSERT INTO d2_hourly_outputs
                            (schedule_id, jam_ke, work_plan, actual_pcs, updated_at)
                        VALUES
                            (%(schedule_id)s, %(jam_ke)s, %(work_plan)s, %(actual_pcs)s, %(updated_at)s)
                        ON DUPLICATE KEY UPDATE
                            work_plan = VALUES(work_plan),
                            actual_pcs = VALUES(actual_pcs),
                            updated_at = VALUES(updated_at)
                        """,
                        payload_hourly,
                    )
            conn.commit()
            return True
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()
    except Exception as exc:
        app.logger.warning("DB save pulse failed: %s", exc)
        return False


def get_pulse_data(tanggal: str | None = None) -> dict:
    target_date = _normalize_date(tanggal)
    db_data = _load_pulse_from_db(target_date)
    if db_data is not None:
        return db_data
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
    fallback = {
        "kpi": {
            "periode_label": "01 – 17 Des 2026",
            "no_of_line": 20,
            "hari_kerja": 26,
            "actual_mtd": 59801,
            "plan_mtd": 68506,
            "ach_mtd": 0.8729,
            "net_var_mtd": -8705,
            "prod_mtd": 9.06,
            "prod_budget_mc": 8.57,
            "act_per_day": 3327,
            "plan_per_day": 4280,
            "prod_bulan": 118093,
            "mc_used_bulan": 13770,
        },
        "weekly": [],
        "trend": [],
        "chiefs": [],
        "lines": [],
    }
    if not os.path.exists(EXCEL_PATH):
        return fallback

    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    try:
        ws_d = wb["DASHBOARD"]
        kpi = {
            "periode_label": "01 – 17 Des 2026",
            "no_of_line": _num(ws_d["F6"].value, 20),
            "hari_kerja": _num(ws_d["H8"].value, 26),
            "actual_mtd": _num(ws_d["B11"].value, 59801),
            "plan_mtd": _num(ws_d["B12"].value, 68506),
            "ach_mtd": _num(ws_d["D11"].value, 0.8729),
            "net_var_mtd": _num(ws_d["F11"].value, -8705),
            "prod_mtd": _num(ws_d["J11"].value, 9.06),
            "prod_budget_mc": _num(ws_d["F8"].value, 8.57),
            "act_per_day": _num(ws_d["B15"].value, 3327),
            "plan_per_day": _num(ws_d["D15"].value, 4280),
            "prod_bulan": _num(ws_d["B6"].value, 118093),
            "mc_used_bulan": _num(ws_d["H6"].value, 13770),
        }

        ws_w = wb["WEEKLY"]
        weekly = []
        for r in range(6, 10):
            wk = ws_w.cell(r, 2).value
            if wk is None:
                continue
            start_dt = ws_w.cell(r, 3).value
            end_dt = ws_w.cell(r, 4).value
            weekly.append(
                {
                    "week": wk,
                    "tgl_mulai": start_dt.strftime("%d %b") if isinstance(start_dt, datetime) else str(start_dt or ""),
                    "tgl_akhir": end_dt.strftime("%d %b") if isinstance(end_dt, datetime) else str(end_dt or ""),
                    "plan_week": _num(ws_w.cell(r, 6).value, 0),
                    "start_up": int(_num(ws_w.cell(r, 8).value, 0)),
                    "running": int(_num(ws_w.cell(r, 9).value, 0)),
                    "off": int(_num(ws_w.cell(r, 10).value, 0)),
                }
            )

        ws_t = wb["TREND"]
        trend = []
        for r in range(6, 33):
            tgl = ws_t.cell(r, 2).value
            act = ws_t.cell(r, 8).value
            plan = ws_t.cell(r, 7).value
            if tgl is not None and (act is not None or plan is not None):
                trend.append(
                    {
                        "tgl": int(_num(tgl, r - 5)),
                        "plan": _num(plan, 0),
                        "actual": _num(act, 0) if act is not None else None,
                    }
                )

        chiefs = []
        for r in range(43, 48):
            chief_name = ws_d.cell(r, 2).value
            if chief_name is None:
                continue
            plan_b = _num(ws_d.cell(r, 4).value, 0)
            plan_m = _num(ws_d.cell(r, 5).value, 0)
            act_m = _num(ws_d.cell(r, 6).value, 0)
            var_m = _num(ws_d.cell(r, 7).value, act_m - plan_m)
            ach_raw = ws_d.cell(r, 8).value
            ach_m = _num(ach_raw, (act_m / plan_m) if plan_m > 0 else 0)
            chiefs.append(
                {
                    "chief": str(chief_name).strip(),
                    "plan_bulan": plan_b,
                    "plan_mtd": plan_m,
                    "actual_mtd": act_m,
                    "variance": var_m,
                    "ach": ach_m,
                    "remarks": str(ws_d.cell(r, 9).value or "").strip(),
                }
            )

        lines = []
        for r in range(51, 75):
            line_code = ws_d.cell(r, 2).value
            sup = ws_d.cell(r, 3).value
            if line_code is None and sup is None:
                break
            if line_code is None:
                continue
            code_str = str(line_code).strip()
            if code_str.upper().startswith("TOTAL"):
                continue
            plan_b = _num(ws_d.cell(r, 4).value, 0)
            plan_m = _num(ws_d.cell(r, 5).value, 0)
            act_m = _num(ws_d.cell(r, 6).value, 0)
            var_m = _num(ws_d.cell(r, 7).value, act_m - plan_m)
            ach_raw = ws_d.cell(r, 8).value
            ach_m = _num(ach_raw, (act_m / plan_m) if plan_m > 0 else 0)
            lines.append(
                {
                    "line": code_str,
                    "supervisor": str(sup or "-").strip(),
                    "chief": str(sup or "-").strip(),
                    "plan_bulan": plan_b,
                    "plan_mtd": plan_m,
                    "actual_mtd": act_m,
                    "variance": var_m,
                    "ach": ach_m,
                    "remarks": str(ws_d.cell(r, 9).value or "").strip(),
                }
            )

        if not lines and "PRODUCTIVITY" in wb.sheetnames:
            ws_p = wb["PRODUCTIVITY"]
            for r in range(11, 35):
                line_code = ws_p.cell(r, 2).value
                if line_code is None:
                    continue
                plan_m = _num(ws_p.cell(r, 6).value, 0)
                act_m = _num(ws_p.cell(r, 7).value, 0)
                lines.append(
                    {
                        "line": str(line_code).strip(),
                        "supervisor": str(ws_p.cell(r, 3).value or "-").strip(),
                        "chief": str(ws_p.cell(r, 3).value or "-").strip(),
                        "mp": int(_num(ws_p.cell(r, 4).value, 0)),
                        "plan_bulan": 0,
                        "plan_mtd": plan_m,
                        "actual_mtd": act_m,
                        "variance": act_m - plan_m,
                        "ach": (act_m / plan_m) if plan_m > 0 else 0,
                        "remarks": "",
                    }
                )

        return {"kpi": kpi, "weekly": weekly, "trend": trend, "chiefs": chiefs, "lines": lines}
    finally:
        wb.close()


def build_live_pulse_payload(tanggal: str | None = None):
    target_date = _normalize_date(tanggal)
    base = load_excel_dashboard()
    kpi = dict(base["kpi"])
    store = get_pulse_data(target_date)
    schedules = store.get("schedules", {})
    hourly = store.get("hourly", [])

    latest_by_key = _latest_hourly_by_key(hourly)
    actual_by_line = {}
    for key, val in latest_by_key.items():
        code = key.split("|", 1)[0]
        actual_by_line[code] = actual_by_line.get(code, 0.0) + val

    if schedules:
        sched_plan = sum(_num(s.get("daily_plan"), 0) for s in schedules.values())
        kpi["plan_per_day"] = sched_plan
    else:
        kpi["plan_per_day"] = 0

    kpi["act_per_day"] = sum(actual_by_line.values())

    by_code = {}
    for s in schedules.values():
        code = str(s.get("line_code") or "").strip().upper()
        if not code:
            continue
        item = by_code.setdefault(
            code,
            {
                "line": code,
                "chief": s.get("buyer_style") or s.get("shift") or "-",
                "supervisor": s.get("buyer_style") or s.get("shift") or "-",
                "plan_mtd": 0.0,
                "actual_mtd": actual_by_line.get(code, 0.0),
            },
        )
        item["plan_mtd"] += _num(s.get("daily_plan"), 0)
        if s.get("buyer_style"):
            item["chief"] = s.get("buyer_style")
            item["supervisor"] = s.get("buyer_style")
    lines_from_db = list(by_code.values())

    hourly_variance = []
    for h in hourly[-10:]:
        plan_h = _num(h.get("work_plan"), 0)
        act_h = _num(h.get("actual_pcs"), 0)
        hourly_variance.append(
            {
                "line": f"Line {h.get('line_code', '-')}",
                "shift": f"{h.get('shift', 'SHIFT')} · HOUR {h.get('jam_ke', '-')}",
                "plan": plan_h,
                "actual": act_h,
            }
        )

    raw_updated = store.get("updated_at", "")
    return {
        "tanggal": target_date,
        "kpi": kpi,
        "chiefs": base["chiefs"],
        "lines": lines_from_db,
        "hourly_variance": hourly_variance,
        "schedules": list(schedules.values()),
        "hourly": hourly,
        "updated_at": raw_updated,
        "updated_at_label": _format_updated_at(raw_updated),
    }


@app.route("/")
def index():
    return redirect(url_for("dashboard"))


@app.route("/dashboard")
def dashboard():
    data = load_excel_dashboard()
    return render_template(
        "dashboard.html",
        kpi=data["kpi"],
        weekly=data["weekly"],
        trend=data["trend"],
        chiefs=data["chiefs"],
        lines=data["lines"],
        excel_updated_at=_get_excel_updated_at(),
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    email = ""
    next_param = request.args.get("next") or request.form.get("next")
    if request.method == "GET" and _is_safe_url(next_param):
        session["next_url"] = next_param

    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        remember = request.form.get("remember") == "1"

        if not email or not password:
            flash("Email/ID dan kata sandi wajib diisi.", "error")
            return render_template("login.html", email=email, next_url=next_param or "")

        user, db_err = _get_user_by_email(email)
        if db_err:
            flash(_db_error_message(), "error")
            return render_template("login.html", email=email, next_url=next_param or "")

        if not user or not check_password_hash(user["password_hash"], password):
            flash("Email/ID atau kata sandi salah.", "error")
            return render_template("login.html", email=email, next_url=next_param or "")

        session.permanent = remember
        session["user_email"] = user["email"]
        session["user_role"] = user["role"]

        next_url = next_param if _is_safe_url(next_param) else session.get("next_url")
        session.pop("next_url", None)
        if not _is_safe_url(next_url):
            next_url = url_for("admin_live_pulse" if user["role"] == "admin" else "input_harian")

        flash(f"Mode input aktif untuk {user['email']} ({user['role']}).", "success")
        return redirect(next_url)

    return render_template("login.html", email=email, next_url=next_param or "")


@app.route("/logout")
def logout():
    session.pop("user_email", None)
    session.pop("user_role", None)
    session.permanent = False
    flash("Sesi input telah ditutup.", "success")
    return redirect(url_for("dashboard"))


@app.route("/input-login")
def input_login():
    session.pop("user_email", None)
    session.pop("user_role", None)
    session["next_url"] = url_for("input_harian")
    flash("Silakan login terlebih dahulu untuk memasukkan data.", "error")
    return redirect(url_for("login", next=url_for("input_harian")))


@app.route("/admin-login")
def admin_login():
    session.pop("user_email", None)
    session.pop("user_role", None)
    session["next_url"] = url_for("admin_live_pulse")
    flash("Silakan login terlebih dahulu untuk mengakses Admin Live Pulse.", "error")
    return redirect(url_for("login", next=url_for("admin_live_pulse")))


@app.route("/beranda")
def beranda():
    return render_template("index.html", nama=session.get("user_email", "Pengunjung"))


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


@app.route("/input-harian", methods=["GET", "POST"])
@role_required("admin", "supervisor")
def input_harian():
    data = load_excel_dashboard()

    if request.method == "POST":
        excel_file = request.files.get("excel_file") or request.files.get("file")
        if excel_file and excel_file.filename:
            if not excel_file.filename.lower().endswith(".xlsx"):
                flash("Format file harus .xlsx.", "error")
                return redirect(url_for("input_harian"))

            try:
                wb = openpyxl.load_workbook(excel_file.stream, data_only=True)
                try:
                    ws = wb.active
                    imported_rows = []
                    for r_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                        if not row or all(v is None for v in row):
                            continue
                        imported_rows.append(
                            {
                                "row": r_idx,
                                "line": str(row[0] or "").strip(),
                                "jenis": str(row[1] or "ACTUAL").strip().upper(),
                                "nilai": _num(row[2] if len(row) > 2 else None, 0.0),
                                "keterangan": str(row[3] or "").strip() if len(row) > 3 else "",
                                "by": session.get("user_email"),
                            }
                        )
                finally:
                    wb.close()
            except Exception as exc:
                app.logger.warning("Excel upload parse failed: %s", exc)
                flash(f"Gagal membaca file Excel: {exc}", "error")
                return redirect(url_for("input_harian"))

            drafts = session.get("input_drafts", [])
            for item in imported_rows:
                drafts.append(
                    {
                        "tanggal": _normalize_date(request.form.get("tanggal")),
                        "jenis": item["jenis"] if item["jenis"] in {"ACTUAL", "LOADING", "JAM", "PLAN"} else "ACTUAL",
                        "line": item["line"] or f"Row {item['row']}",
                        "nilai": item["nilai"],
                        "keterangan": item["keterangan"] or f"Import {excel_file.filename}",
                        "by": item["by"],
                    }
                )
            session["input_drafts"] = drafts
            flash(
                f"Berhasil memproses {len(imported_rows)} baris dari {excel_file.filename}.",
                "success",
            )
            return redirect(url_for("input_harian"))

        tanggal = request.form.get("tanggal", "").strip()
        jenis = request.form.get("jenis", "ACTUAL").strip().upper()
        line = request.form.get("line", "").strip()
        keterangan = request.form.get("keterangan", "").strip()
        nilai_raw = request.form.get("nilai", "").strip().replace(",", ".")

        if jenis not in {"ACTUAL", "LOADING", "JAM", "PLAN"}:
            flash("Jenis input tidak valid.", "error")
            return redirect(url_for("input_harian"))

        try:
            nilai = float(nilai_raw)
        except ValueError:
            flash("Nilai harus berupa angka yang valid.", "error")
            return redirect(url_for("input_harian"))

        drafts = session.get("input_drafts", [])
        drafts.append(
            {
                "tanggal": tanggal,
                "jenis": jenis,
                "line": line,
                "nilai": nilai,
                "keterangan": keterangan,
                "by": session.get("user_email"),
            }
        )
        session["input_drafts"] = drafts
        flash(f"Draft {jenis} Line {line} ({tanggal}): {nilai:g} tersimpan.", "success")
        return redirect(url_for("input_harian"))

    return render_template(
        "input_harian.html",
        user_email=session.get("user_email"),
        lines=data.get("lines", []),
        drafts=session.get("input_drafts", []),
        excel_exists=os.path.exists(EXCEL_PATH),
        excel_last_updated=_get_excel_updated_at(),
    )


@app.route("/admin/live-pulse", methods=["GET", "POST"])
@role_required("admin")
def admin_live_pulse():
    if request.method == "POST":
        tanggal_str = _normalize_date(request.form.get("tanggal"))
        line_code = request.form.get("line_code", "").strip().upper()
        buyer_style = request.form.get("buyer_style", "").strip()
        daily_plan = _num(request.form.get("daily_plan"), 0)
        work_plan = _num(request.form.get("work_plan"), 0)
        working_min = int(_num(request.form.get("working_min"), 0))
        start_time = request.form.get("start_time", "07:00").strip() or "07:00"
        shift = request.form.get("shift", "MORNING").strip().upper()
        jam_ke = int(_num(request.form.get("jam_ke"), 1))
        actual_pcs = _num(request.form.get("actual_pcs"), 0)
        now_str = datetime.now(WIB).strftime("%Y-%m-%d %H:%M:%S")

        if not line_code:
            flash("Nama Line wajib diisi.", "error")
            return redirect(url_for("admin_live_pulse", date=tanggal_str))

        schedule_entry = {
            "tanggal": tanggal_str,
            "line_code": line_code,
            "buyer_style": buyer_style,
            "daily_plan": daily_plan,
            "work_plan": work_plan,
            "working_min": working_min,
            "start_time": start_time,
            "shift": shift,
            "updated_at": now_str,
        }
        hourly_entry = {
            "tanggal": tanggal_str,
            "line_code": line_code,
            "shift": shift,
            "jam_ke": jam_ke,
            "work_plan": work_plan,
            "actual_pcs": actual_pcs,
            "updated_at": now_str,
        }

        saved_db = _save_pulse_to_db(schedule_entry, hourly_entry)

        json_store = _load_pulse_store()
        sched_key = f"{tanggal_str}|{_norm_key(line_code, shift)}"
        json_store["schedules"][sched_key] = schedule_entry

        hourly = json_store.get("hourly", [])
        replaced = False
        for item in hourly:
            item_date = str(item.get("tanggal") or "").strip()[:10]
            if (
                item_date == tanggal_str
                and _norm_key(item.get("line_code"), item.get("shift")) == _norm_key(line_code, shift)
                and int(item.get("jam_ke", 0)) == jam_ke
            ):
                item["tanggal"] = tanggal_str
                item["work_plan"] = work_plan
                item["actual_pcs"] = actual_pcs
                item["updated_at"] = now_str
                replaced = True
                break
        if not replaced:
            hourly.append(hourly_entry)

        json_store["hourly"] = hourly
        json_store["updated_at"] = now_str
        _save_pulse_store(json_store)

        db_label = "PostgreSQL/Supabase" if USE_POSTGRES else "MySQL"
        if saved_db:
            flash(f"Data Line {line_code} ({tanggal_str}, {shift}, Jam {jam_ke}) tersimpan ke {db_label}.", "success")
        else:
            flash(f"{db_label} gagal menyimpan; cek log. Data Line {line_code} disimpan ke cadangan JSON.", "error")
        return redirect(url_for("admin_live_pulse", date=tanggal_str))

    selected_date = _normalize_date(request.args.get("date"))
    store = get_pulse_data(selected_date)

    hourly_list = store.get("hourly", [])
    latest_hourly_totals = _latest_hourly_by_key(hourly_list)
    max_jam_by_line = {}
    for h in hourly_list:
        code = str(h.get("line_code") or "").strip().upper()
        jk = int(_num(h.get("jam_ke"), 0))
        if code and jk > max_jam_by_line.get(code, 0):
            max_jam_by_line[code] = jk

    next_jam_map = {code: jk + 1 for code, jk in max_jam_by_line.items()}
    raw_updated = store.get("updated_at", "")

    return render_template(
        "admin_live_pulse.html",
        today=_format_date_label(selected_date),
        today_iso=selected_date,
        schedules=list(store.get("schedules", {}).values()),
        hourly=hourly_list,
        hourly_totals=latest_hourly_totals,
        latest_hourly_totals=latest_hourly_totals,
        next_jam_map=next_jam_map,
        updated_at=raw_updated,
        updated_at_label=_format_updated_at(raw_updated),
    )


@app.get("/api/live-pulse")
def api_live_pulse():
    selected_date = _normalize_date(request.args.get("date"))
    payload = build_live_pulse_payload(selected_date)
    return jsonify(
        {
            "tanggal": selected_date,
            "kpi": {
                "plan_per_day": payload["kpi"].get("plan_per_day", 0),
                "act_per_day": payload["kpi"].get("act_per_day", 0),
                "updated_at": payload["updated_at"],
            },
            "schedules": payload["schedules"],
            "hourly": payload["hourly"],
            "hourly_variance": payload["hourly_variance"],
            "updated_at": payload["updated_at"],
            "updated_at_label": payload["updated_at_label"],
            "excel_updated_at": _get_excel_updated_at(),
        }
    )


@app.route("/live-pulse")
def live_pulse():
    selected_date = _normalize_date(request.args.get("date"))
    payload = build_live_pulse_payload(selected_date)
    return render_template(
        "live_pulse.html",
        kpi=payload["kpi"],
        chiefs=payload["chiefs"],
        lines=payload["lines"],
        hourly_variance=payload["hourly_variance"],
        updated_at=payload["updated_at"],
        updated_at_label=payload["updated_at_label"],
        excel_updated_at=_get_excel_updated_at(),
    )


# ________________Weekly-shipment_________________


@app.route("/weekly-shipment")
def weekly_shipment():
    return render_template("weekly_shipment.html")


@app.route("/api/weekly-shipment", methods=["GET"])
def api_weekly_shipment():
    try:
        conn = get_db_conn()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT week_no, sew_plan, sew_actual, tra_plan, tra_actual,
                           pol_plan, pol_actual, shp_plan, shp_actual, updated_at
                    FROM weekly_shipment_data
                    ORDER BY week_no ASC
                    """
                )
                weeks = cur.fetchall()
                cur.execute(
                    """
                    SELECT id, lim_sew_tra, lim_tra_pol, lim_pol_shp, upd_label, updated_at
                    FROM weekly_shipment_settings
                    WHERE id = 1
                    """
                )
                settings = cur.fetchone()
        finally:
            conn.close()
        return jsonify({"ok": True, "weeks": weeks, "settings": settings})
    except Exception as exc:
        app.logger.warning("Weekly shipment load failed: %s", exc)
        return jsonify({"ok": False, "error": str(exc)}), 500