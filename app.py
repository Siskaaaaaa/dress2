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
from pathlib import Path
from flask import make_response
from datetime import datetime
import json
from zoneinfo import ZoneInfo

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

    wb = None
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
        ws_d = wb["DASHBOARD"] if "DASHBOARD" in wb.sheetnames else None
        if ws_d is None:
            return fallback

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

        weekly = []
        if "WEEKLY" in wb.sheetnames:
            ws_w = wb["WEEKLY"]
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

        trend = []
        if "TREND" in wb.sheetnames:
            ws_t = wb["TREND"]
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
    except Exception as exc:
        app.logger.warning("Excel dashboard load failed, using fallback: %s", exc)
        return fallback
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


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


def _build_weekly_fallback_rows() -> list[dict]:
    base = load_excel_dashboard()
    rows = []
    cumm_plan = 0.0
    cumm_actual = 0.0
    has_actual = False

    for idx, w in enumerate(base.get("weekly") or [], start=1):
        wk_num = int(_num(w.get("week"), idx))
        plan_w = float(_num(w.get("plan_week"), 0.0))
        running_lines = int(_num(w.get("running"), 0))
        work_days = 5 if running_lines > 0 else 4

        actual_raw = w.get("actual_week")
        actual_w = float(_num(actual_raw, 0.0)) if actual_raw is not None else None
        if actual_w is not None:
            has_actual = True

        cumm_plan += plan_w
        if actual_w is not None:
            cumm_actual += actual_w

        rows.append(
            {
                "week_num": wk_num,
                "week_label": f"Week {wk_num}",
                "working_days": work_days,
                "weekly_plan": plan_w,
                "weekly_actual": actual_w,
                "cumm_plan": cumm_plan,
                "cumm_actual": cumm_actual if (has_actual and actual_w is not None) else None,
                "avg_plan": round(plan_w / work_days, 1) if work_days else 0.0,
                "avg_actual": round(actual_w / work_days, 1) if (actual_w is not None and work_days) else None,
            }
        )

    if not rows:
        seed = [
            (1, 5, 15869.0, 15869.0),
            (2, 5, 27121.0, 26108.0),
            (3, 5, 29292.0, 28294.0),
            (4, 5, 22155.0, None),
            (5, 4, 23696.0, None),
        ]
        for wk_num, days, p_val, a_val in seed:
            cumm_plan += p_val
            if a_val is not None:
                cumm_actual += a_val
                has_actual = True
            rows.append(
                {
                    "week_num": wk_num,
                    "week_label": f"Week {wk_num}",
                    "working_days": days,
                    "weekly_plan": p_val,
                    "weekly_actual": a_val,
                    "cumm_plan": cumm_plan,
                    "cumm_actual": cumm_actual if (has_actual and a_val is not None) else None,
                    "avg_plan": round(p_val / days, 1),
                    "avg_actual": round(a_val / days, 1) if a_val is not None else None,
                }
            )
    return rows

def load_weekly_performance_payload(
    month_label: str = "December 2026",
    department: str = "Dress 2",
    line_code: str = "all",
    view_mode: str = "weekly",
) -> dict:
    month_clean = (month_label or "December 2026").strip()
    dept_clean = (department or "Dress 2").strip()
    line_clean = (line_code or "all").strip().lower()

    db_rows = []
    source_label = f"EXCEL FALLBACK · {_get_excel_updated_at()}"

    if USE_POSTGRES:
        try:
            conn = get_db_conn()
            try:
                with conn.cursor() as cur:
                    cur.execute(
                        """
                        SELECT
                            week_num, week_label, working_days,
                            weekly_plan, weekly_actual, cumm_plan, cumm_actual,
                            source_label, updated_at
                        FROM d2_weekly_performance
                        WHERE month_label = %s
                          AND department = %s
                          AND LOWER(line_code) = %s
                        ORDER BY week_num ASC
                        """,
                        (month_clean, dept_clean, line_clean),
                    )
                    fetched = cur.fetchall()
            finally:
                conn.close()

            if fetched:
                cumm_plan = 0.0
                cumm_actual = 0.0
                for r in fetched:
                    wk_num = int(_num(r.get("week_num"), 1))
                    days = max(1, int(_num(r.get("working_days"), 5)))
                    p_val = float(_num(r.get("weekly_plan"), 0.0))
                    a_raw = r.get("weekly_actual")
                    a_val = float(_num(a_raw, 0.0)) if a_raw is not None else None

                    cumm_plan = float(_num(r.get("cumm_plan"), cumm_plan + p_val))
                    if a_val is not None:
                        cumm_actual = (
                            float(_num(r.get("cumm_actual"), cumm_actual + a_val))
                            if r.get("cumm_actual") is not None
                            else cumm_actual + a_val
                        )
                    db_rows.append(
                        {
                            "week_num": wk_num,
                            "week_label": str(r.get("week_label") or f"Week {wk_num}"),
                            "working_days": days,
                            "weekly_plan": p_val,
                            "weekly_actual": a_val,
                            "cumm_plan": cumm_plan,
                            "cumm_actual": cumm_actual if a_val is not None else None,
                            "avg_plan": round(p_val / days, 1),
                            "avg_actual": round(a_val / days, 1) if a_val is not None else None,
                        }
                    )
                latest_ts = fetched[-1].get("updated_at")
                ts_label = _format_updated_at(str(latest_ts)) if latest_ts else "SUPABASE"
                source_label = f"SUPABASE DB · UPDATED {ts_label}"
        except Exception as exc:
            app.logger.warning("Weekly performance DB load failed: %s", exc)

    rows = db_rows if db_rows else _build_weekly_fallback_rows()

    actual_weeks = [r for r in rows if r["weekly_actual"] is not None]
    plan_to_date = sum(r["weekly_plan"] for r in actual_weeks)
    actual_to_date = sum(r["weekly_actual"] for r in actual_weeks)
    variance = actual_to_date - plan_to_date
    achievement_pct = round((actual_to_date / plan_to_date) * 100, 1) if plan_to_date > 0 else 0.0

    trend_notes = []
    attention_notes = []
    for r in actual_weeks:
        diff = int(round(r["weekly_actual"] - r["weekly_plan"]))
        if diff >= 0:
            trend_notes.append(f"on plan {r['week_label']}")
        else:
            attention_notes.append(f"{r['week_label']} ({diff:,})")

    return {
        "filters": {
            "month": month_clean,
            "department": dept_clean,
            "line": line_clean,
            "view": view_mode or "weekly",
        },
        "rows": rows,
        "chart": {
            "labels": [r["week_label"] for r in rows],
            "cumm_plan": [r["cumm_plan"] for r in rows],
            "cumm_actual": [r["cumm_actual"] for r in rows],
            "avg_plan": [r["avg_plan"] for r in rows],
            "avg_actual": [r["avg_actual"] for r in rows],
        },
        "kpi": {
            "achievement_pct": achievement_pct,
            "variance": int(round(variance)),
            "trend_text": ", ".join(trend_notes) if trend_notes else "menunggu data actual",
            "attention_text": ", ".join(attention_notes) if attention_notes else "tidak ada deviasi negatif",
            "source_badge": source_label,
        },
    }

@app.route("/")
def index():
    return redirect(url_for("dashboard"))

@app.route("/login", methods=["GET", "POST"])
def login():
    email = ""
    next_param = request.args.get("next") or request.form.get("next")
    if request.method == "GET" and _is_safe_url(next_param):
        session["next_url"] = next_param
    next_url = request.args.get("next") or session.get("next_url") or url_for("dashboard")

    if request.method == "POST":
        email = (request.form.get("email") or "").strip().lower()
        password = request.form.get("password") or ""
        remember = request.form.get("remember") == "1"
        next_url = request.form.get("next") or next_url

        if not email or not password:
            flash("Email/ID dan kata sandi wajib diisi.", "error")
            return render_template("login.html", email=email, next_url=next_param or "")

        user, db_err = _get_user_by_email(email)
        if db_err and not user:
            flash(_db_error_message(), "error")
            return render_template("login.html", email=email, next_url=next_param or ""), 500

        if not user or not check_password_hash(user["password_hash"], password):
            flash("Email/ID atau kata sandi salah.", "error")
            return render_template("login.html", email=email, next_url=next_param or "")

        session.permanent = remember
        session["user_email"] = user["email"]
        session["user_role"] = user.get("role", "supervisor")
        session.pop("next_url", None)
        flash("Login berhasil.", "success")
        target = next_url if _is_safe_url(next_url) else url_for("dashboard")
        return redirect(target)

    return render_template("login.html", email=email, next_url=next_url)


@app.route("/logout")
def logout():
    session.clear()
    flash("Anda telah logout.", "success")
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
    session["next_url"] = url_for("live_pulse")
    flash("Silakan login terlebih dahulu untuk mengakses Admin Live Pulse.", "error")
    return redirect(url_for("login", next=url_for("live_pulse")))


@app.route("/dashboard")
def dashboard():
    tanggal = _normalize_date(request.args.get("tanggal"))
    excel_data = load_excel_dashboard()
    payload = build_live_pulse_payload(tanggal)
    return render_template(
        "dashboard.html",
        tanggal=tanggal,
        tanggal_label=_format_date_label(tanggal),
        kpi=payload["kpi"],
        weekly=excel_data["weekly"],
        trend=excel_data["trend"],
        chiefs=payload["chiefs"],
        lines=payload["lines"],
        hourly_variance=payload["hourly_variance"],
        updated_at_label=payload["updated_at_label"],
        excel_updated_at=_get_excel_updated_at(),
    )


@app.route("/live-pulse", endpoint="live_pulse")
def live_pulse():
    tanggal = _normalize_date(request.args.get("tanggal"))
    payload = build_live_pulse_payload(tanggal)
    return render_template(
        "live_pulse.html",
        tanggal=tanggal,
        tanggal_label=_format_date_label(tanggal),
        payload=payload,
    )


@app.route("/beranda")
def beranda():
    return render_template("index.html", nama=session.get("user_email", "Pengunjung"))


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


def sync_imported_rows_to_performance(imported_items, mode="merge"):
    """
    Sinkronkan baris hasil upload/input harian ke sumber data Dashboard & Weekly.
    Hubungkan bagian DB/Supabase atau master Excel sesuai helper yang ada di app.py.
    """
    if not imported_items:
        return

    # 1. Jika ada fungsi tulis/merge master Excel atau upsert Supabase, panggil di sini.
    #    Contoh:
    #    if mode == "replace_master" and "replace_master_excel_rows" in globals():
    #        replace_master_excel_rows(imported_items)
    #    elif "merge_rows_to_master_excel" in globals():
    #        merge_rows_to_master_excel(imported_items, mode=mode)
    #
    #    if "upsert_weekly_performance_rows" in globals():
    #        upsert_weekly_performance_rows(imported_items)

    # 2. Bersihkan cache jika loader memakai @lru_cache atau cache dict
    for fn_name in ("load_excel_dashboard", "load_weekly_performance_payload"):
        fn = globals().get(fn_name)
        if fn and hasattr(fn, "cache_clear"):
            fn.cache_clear()


@app.route("/input-harian", methods=["GET", "POST"])
@role_required("admin", "supervisor")
def input_harian():
    data = load_excel_dashboard()
    if request.method == "POST":
        mode = (request.form.get("mode") or "merge").strip().lower()
        if mode not in {"merge", "replace_master"}:
            mode = "merge"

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
                        jenis_raw = str(row[1] or "ACTUAL").strip().upper()
                        imported_rows.append(
                            {
                                "row": r_idx,
                                "line": str(row[0] or "").strip(),
                                "jenis": jenis_raw if jenis_raw in {"ACTUAL", "LOADING", "JAM", "PLAN"} else "ACTUAL",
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

            if not imported_rows:
                flash("File Excel tidak memiliki baris data yang bisa diproses.", "warning")
                return redirect(url_for("input_harian"))

            tanggal_upload = _normalize_date(request.form.get("tanggal"))
            normalized_items = [
                {
                    "tanggal": tanggal_upload,
                    "jenis": item["jenis"],
                    "line": item["line"] or f"Row {item['row']}",
                    "nilai": item["nilai"],
                    "keterangan": item["keterangan"] or f"Import {excel_file.filename}",
                    "by": item["by"],
                }
                for item in imported_rows
            ]

            drafts = session.get("input_drafts", [])
            drafts.extend(normalized_items)
            session["input_drafts"] = drafts[-200:]

            try:
                sync_imported_rows_to_performance(normalized_items, mode=mode)
                flash(
                    f"Berhasil memproses {len(imported_rows)} baris dari {excel_file.filename} & menyinkronkan Dashboard + Weekly Performance.",
                    "success",
                )
            except Exception as exc:
                app.logger.warning("Sync to dashboard/weekly failed: %s", exc)
                flash(
                    f"Draft tersimpan ({len(imported_rows)} baris), tapi sinkronisasi ke Dashboard/Weekly gagal: {exc}",
                    "warning",
                )
            return redirect(url_for("input_harian"))

        tanggal = _normalize_date(request.form.get("tanggal"))
        jenis = (request.form.get("jenis") or "ACTUAL").strip().upper()
        line = (request.form.get("line") or "").strip()
        keterangan = (request.form.get("keterangan") or "").strip()
        nilai_raw = (request.form.get("nilai") or "").strip().replace(",", ".")

        if not line:
            flash("Line wajib diisi.", "error")
            return redirect(url_for("input_harian"))
        if jenis not in {"ACTUAL", "LOADING", "JAM", "PLAN"}:
            flash("Jenis input tidak valid.", "error")
            return redirect(url_for("input_harian"))
        try:
            nilai = float(nilai_raw)
        except ValueError:
            flash("Nilai harus berupa angka yang valid.", "error")
            return redirect(url_for("input_harian"))

        entry = {
            "tanggal": tanggal,
            "jenis": jenis,
            "line": line,
            "nilai": nilai,
            "keterangan": keterangan,
            "by": session.get("user_email"),
        }
        drafts = session.get("input_drafts", [])
        drafts.append(entry)
        session["input_drafts"] = drafts[-200:]

        try:
            sync_imported_rows_to_performance([entry], mode="merge")
            flash("Draft input harian tersimpan & tersinkron ke Dashboard + Weekly Performance.", "success")
        except Exception as exc:
            app.logger.warning("Sync single draft failed: %s", exc)
            flash(f"Draft tersimpan, tapi gagal sinkron ke Dashboard/Weekly: {exc}", "warning")

        return redirect(url_for("input_harian"))

    return render_template(
        "input_harian.html",
        drafts=session.get("input_drafts", []),
        lines=data.get("lines", []),
    )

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

##________________________WEEK SHIPMENT_____________________#

WIB = ZoneInfo("Asia/Jakarta")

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

@app.route("/api/live-pulse")
def api_live_pulse():
    tanggal = _normalize_date(request.args.get("tanggal"))
    return jsonify(build_live_pulse_payload(tanggal))

OT_UPLOAD_DIR = Path(__file__).resolve().parent / "uploads" / "ot"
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

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=int(os.environ.get("PORT", "5000")))