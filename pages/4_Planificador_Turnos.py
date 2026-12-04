import copy
import datetime as dt
import html
import io
import json
import re
import unicodedata
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Planificador de Turnos Operativos", layout="wide")

DAYS_ES = ["LUNES", "MARTES", "MIÉRCOLES", "JUEVES", "VIERNES", "SÁBADO", "DOMINGO"]
SHORT_DAYS_ES = ["LUN", "MAR", "MIÉ", "JUE", "VIE", "SÁB", "DOM"]
MONTHS_ES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]

CARGOS_ORDEN = [
    "Analista de Operaciones",
    "Auxiliar de Operaciones",
    "Operador Líder",
    "Técnico de Operaciones",
    "Auxiliar de Alistamiento",
    "Conductor de Operaciones",
    "Personal de Mantenimiento",
]

SPECIAL_STATES = ("L", "VACACIONES", "SUSPEND", "INCAPACIDAD", "PERMISO")
NOVEDAD_OPTIONS = ["VACACIONES", "SUSPEND", "L", "INCAPACIDAD", "PERMISO"]

DEFAULT_ROLE_CONFIGS = {
    "Analista de Operaciones": {
        "rotation_pool": ["19:00-27:00", "11:00-19:00", "06:00-15:00", "03:00-11:00"],
        "daily_targets": {"19:00-27:00": 1, "11:00-19:00": 1, "06:00-15:00": 0, "03:00-11:00": 1},
        "saturday_targets": {"19:00-27:00": 1, "11:00-19:00": 1, "06:00-15:00": 0, "03:00-11:00": 1},
        "sunday_targets": {"19:00-27:00": 1, "11:00-19:00": 1, "06:00-15:00": 0, "03:00-11:00": 1},
        "overtime_enabled": True,
        "overtime_default_hours": 4.0,
    },
    "Auxiliar de Operaciones": {
        "rotation_pool": ["19:00-27:00", "23:00-31:00", "11:00-19:00", "03:00-11:00"],
        "daily_targets": {"19:00-27:00": 2, "23:00-31:00": 1, "11:00-19:00": 2, "03:00-11:00": 2},
        "saturday_targets": {"19:00-27:00": 2, "23:00-31:00": 1, "11:00-19:00": 2, "03:00-11:00": 2},
        "sunday_targets": {"19:00-27:00": 2, "23:00-31:00": 1, "11:00-19:00": 2, "03:00-11:00": 2},
        "overtime_enabled": True,
        "overtime_default_hours": 4.0,
    },
    "Operador Líder": {
        "rotation_pool": ["20:00-28:00"],
        "daily_targets": {"20:00-28:00": 1},
        "saturday_targets": {"20:00-28:00": 1},
        "sunday_targets": {"20:00-28:00": 1},
        "overtime_enabled": True,
        "overtime_default_hours": 4.0,
    },
    "Técnico de Operaciones": {
        "rotation_pool": ["19:00-27:00", "11:00-19:00", "03:00-11:00"],
        "daily_targets": {"19:00-27:00": 1, "11:00-19:00": 2, "03:00-11:00": 2},
        "saturday_targets": {"19:00-27:00": 1, "11:00-19:00": 2, "03:00-11:00": 2},
        "sunday_targets": {"19:00-27:00": 1, "11:00-19:00": 2, "03:00-11:00": 2},
        "overtime_enabled": True,
        "overtime_default_hours": 4.0,
    },
    "Auxiliar de Alistamiento": {
        "rotation_pool": ["22:00-30:00", "20:00-28:00", "08:00-17:00"],
        "daily_targets": {"22:00-30:00": 1, "20:00-28:00": 1, "08:00-17:00": 1},
        "saturday_targets": {"22:00-30:00": 1, "20:00-28:00": 1, "08:00-17:00": 1},
        "sunday_targets": {"22:00-30:00": 1, "20:00-28:00": 1, "08:00-17:00": 1},
        "overtime_enabled": True,
        "overtime_default_hours": 4.0,
    },
    "Conductor de Operaciones": {
        "rotation_pool": ["11:00-18:00", "03:00-10:00"],
        "daily_targets": {"11:00-18:00": 1, "03:00-10:00": 1},
        "saturday_targets": {"11:00-18:00": 1, "03:00-10:00": 1},
        "sunday_targets": {"11:00-18:00": 1, "03:00-10:00": 1},
        "overtime_enabled": True,
        "overtime_default_hours": 4.0,
    },
    "Personal de Mantenimiento": {
        "rotation_pool": ["08:00-17:00"],
        "daily_targets": {"08:00-17:00": 1},
        "saturday_targets": {"08:00-17:00": 1},
        "sunday_targets": {"08:00-17:00": 1},
        "overtime_enabled": False,
        "overtime_default_hours": 4.0,
    },
}

DEFAULT_RULES = {
    "min_rest_between": 12,
    "min_rest_off": 24,
    "min_work_between_off": 5,
    "max_consecutive": 7,
    "rotate_after_off": True,
    "auto_assign_at": True,
    "avoid_at_on_cap": True,
    "use_equity": True,
}

SEED_EMPLOYEES = [
    {"id": "12896", "codigo": "12896", "nombre": "Alexis Mojica", "cargo": "Analista de Operaciones", "puede_at": True, "activo": True},
    {"id": "13563", "codigo": "13563", "nombre": "Kathleen Batista", "cargo": "Analista de Operaciones", "puede_at": True, "activo": True},
    {"id": "12520", "codigo": "12520", "nombre": "Keily Agrazal", "cargo": "Analista de Operaciones", "puede_at": True, "activo": True},
    {"id": "3332", "codigo": "3332", "nombre": "Kevin Pitty", "cargo": "Analista de Operaciones", "puede_at": False, "activo": True},
    {"id": "669", "codigo": "669", "nombre": "Roberto Velarde", "cargo": "Analista de Operaciones", "puede_at": False, "activo": True},
    {"id": "4211", "codigo": "4211", "nombre": "Dariel Cardales", "cargo": "Auxiliar de Operaciones", "puede_at": True, "activo": True},
    {"id": "3393", "codigo": "3393", "nombre": "David Vega", "cargo": "Auxiliar de Operaciones", "puede_at": True, "activo": True},
    {"id": "13488", "codigo": "13488", "nombre": "Edwin Aranda", "cargo": "Auxiliar de Operaciones", "puede_at": True, "activo": True},
    {"id": "12717", "codigo": "12717", "nombre": "Francisco Delgado", "cargo": "Auxiliar de Operaciones", "puede_at": True, "activo": True},
    {"id": "12644", "codigo": "12644", "nombre": "Idelfonso Sánchez", "cargo": "Auxiliar de Operaciones", "puede_at": False, "activo": True},
    {"id": "13580", "codigo": "13580", "nombre": "Juan Patiño", "cargo": "Auxiliar de Operaciones", "puede_at": False, "activo": True},
    {"id": "81569", "codigo": "81569", "nombre": "Kathleen Amat", "cargo": "Auxiliar de Operaciones", "puede_at": False, "activo": True},
    {"id": "10142", "codigo": "10142", "nombre": "Javier Caballero", "cargo": "Auxiliar de Operaciones", "puede_at": False, "activo": True},
    {"id": "4607", "codigo": "4607", "nombre": "Nelson Mojica", "cargo": "Auxiliar de Operaciones", "puede_at": True, "activo": True},
    {"id": "759", "codigo": "759", "nombre": "Daniel Solis", "cargo": "Operador Líder", "puede_at": False, "activo": True},
    {"id": "10043", "codigo": "10043", "nombre": "Gilberto Torrero", "cargo": "Operador Líder", "puede_at": False, "activo": True},
    {"id": "13479", "codigo": "13479", "nombre": "Edier Barrios", "cargo": "Técnico de Operaciones", "puede_at": False, "activo": True},
    {"id": "12560", "codigo": "12560", "nombre": "Estefany Villamil", "cargo": "Técnico de Operaciones", "puede_at": False, "activo": True},
    {"id": "11383", "codigo": "11383", "nombre": "Kathia Gonzalez", "cargo": "Técnico de Operaciones", "puede_at": False, "activo": True},
    {"id": "671", "codigo": "671", "nombre": "Luis Guardao", "cargo": "Técnico de Operaciones", "puede_at": False, "activo": True},
    {"id": "11889", "codigo": "11889", "nombre": "Daniel Barría", "cargo": "Auxiliar de Alistamiento", "puede_at": False, "activo": True},
    {"id": "13031", "codigo": "13031", "nombre": "Ismael Caballero", "cargo": "Auxiliar de Alistamiento", "puede_at": False, "activo": True},
    {"id": "9939", "codigo": "9939", "nombre": "Kevin Miranda", "cargo": "Auxiliar de Alistamiento", "puede_at": False, "activo": True},
    {"id": "11408", "codigo": "11408", "nombre": "Luis Castillo", "cargo": "Auxiliar de Alistamiento", "puede_at": False, "activo": True},
    {"id": "974", "codigo": "974", "nombre": "José De León", "cargo": "Conductor de Operaciones", "puede_at": False, "activo": True},
    {"id": "11824", "codigo": "11824", "nombre": "Raúl Marín", "cargo": "Conductor de Operaciones", "puede_at": False, "activo": True},
    {"id": "11200", "codigo": "11200", "nombre": "Alex González", "cargo": "Personal de Mantenimiento", "puede_at": False, "activo": True},
]

SEED_WEEK_RAW = {
    "12896": ["03:00-11:00 AT", "03:00-11:00 AT", "03:00-11:00 AT", "03:00-11:00", "03:00-11:00 AT", "03:00-11:00", "L"],
    "13563": ["VACACIONES", "VACACIONES", "VACACIONES", "VACACIONES", "VACACIONES", "L", "03:00-11:00"],
    "12520": ["11:00-19:00", "11:00-19:00", "11:00-19:00", "11:00-19:00", "L", "19:00-27:00", "19:00-27:00"],
    "3332": ["19:00-27:00", "19:00-27:00", "19:00-27:00", "19:00-27:00", "19:00-27:00", "L", "11:00-19:00"],
    "669": ["L", "06:00-15:00", "06:00-15:00", "06:00-15:00 CAP", "08:00-17:00", "11:00-19:00", "08:00-17:00"],
    "4211": ["03:00-11:00", "03:00-11:00", "03:00-11:00", "03:00-11:00 AT", "SUSPEND", "03:00-11:00", "L"],
    "3393": ["L", "SUSPEND", "11:00-19:00", "11:00-19:00", "11:00-27:00", "11:00-19:00", "11:00-19:00 AT"],
    "13488": ["11:00-19:00", "11:00-19:00", "L", "03:00-11:00", "03:00-11:00", "19:00-27:00", "19:00-27:00"],
    "12717": ["VACACIONES", "VACACIONES", "VACACIONES", "VACACIONES", "VACACIONES", "03:00-11:00 AT", "03:00-11:00"],
    "12644": ["03:00-11:00", "03:00-11:00", "03:00-11:00", "03:00-11:00", "03:00-11:00", "L", "03:00-11:00"],
    "13580": ["19:00-27:00", "19:00-27:00", "19:00-27:00", "19:00-27:00", "L", "23:00-35:00", "23:00-31:00"],
    "81569": ["23:00-31:00", "23:00-31:00", "23:00-31:00", "23:00-31:00", "23:00-31:00", "L", "11:00-19:00"],
    "10142": ["23:00-31:00", "23:00-31:00", "23:00-31:00", "23:00-31:00", "23:00-31:00", "L", "23:00-31:00"],
    "4607": ["11:00-19:00", "11:00-19:00", "11:00-19:00", "11:00-19:00 AT/CAP", "11:00-19:00", "11:00-19:00 AT", "L"],
    "759": ["20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "L", "20:00-28:00"],
    "10043": ["20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "L", "20:00-28:00", "20:00-28:00"],
    "13479": ["11:00-19:00", "11:00-19:00", "11:00-19:00", "L", "03:00-19:00", "03:00-11:00", "03:00-11:00"],
    "12560": ["19:00-27:00", "19:00-27:00", "19:00-27:00", "19:00-27:00", "19:00-27:00", "L", "11:00-19:00"],
    "11383": ["11:00-19:00", "11:00-19:00", "11:00-19:00", "11:00-19:00", "11:00-19:00", "11:00-19:00", "L"],
    "671": ["03:00-11:00", "03:00-11:00", "03:00-11:00 CAP", "03:00-11:00", "L", "19:00-27:00", "19:00-27:00"],
    "11889": ["20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "L", "22:00-30:00", "22:00-30:00"],
    "13031": ["22:00-30:00", "22:00-30:00", "22:00-30:00", "22:00-30:00", "22:00-30:00", "L", "08:00-17:00"],
    "9939": ["08:00-17:00", "08:00-17:00", "08:00-17:00", "08:00-17:00", "08:00-17:00", "L", "08:00-17:00"],
    "11408": ["20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "20:00-28:00", "L"],
    "974": ["03:00-10:00", "03:00-10:00", "03:00-10:00", "03:00-10:00", "03:00-10:00", "L", "11:00-18:00"],
    "11824": ["11:00-18:00", "11:00-18:00", "11:00-18:00", "11:00-18:00", "L", "03:00-10:00", "03:00-10:00"],
    "11200": ["08:00-17:00", "08:00-17:00", "08:00-17:00", "08:00-17:00", "08:00-17:00", "08:00-17:00", "L"],
}

TABLE_CSS = """<style>
.pt-wrap{overflow-x:auto;border:1px solid #CBD5E1;border-radius:8px;background:#FFF;margin-bottom:10px}
.pt-tbl{border-collapse:collapse;width:100%;font-family:system-ui,-apple-system,sans-serif;font-size:12px}
.pt-th{padding:9px 10px;border:1px solid #CBD5E1;background:#F1F5F9;color:#0F172A;font-size:12px;text-align:left;white-space:nowrap}
.pt-thd{padding:9px 10px;border:1px solid #CBD5E1;background:#F1F5F9;color:#0F172A;font-size:12px;text-align:center;min-width:144px;white-space:nowrap}
.pt-td{padding:8px 10px;border:1px solid #CBD5E1;white-space:nowrap}
.pt-cell{min-width:144px;height:42px;padding:8px 10px;font-weight:800;font-size:14px;text-align:center;white-space:nowrap}
.pt-gcell{min-width:136px;padding:7px 9px;text-align:center;white-space:nowrap}
.pt-b{display:inline-block;padding:1px 5px;border-radius:3px;font-size:9px;font-weight:700;vertical-align:middle}
</style>"""


def esc(text):
    return html.escape(str(text or ""), quote=True)


def strip_accents(text):
    return "".join(c for c in unicodedata.normalize("NFD", str(text)) if unicodedata.category(c) != "Mn")


def current_monday_iso():
    t = dt.date.today()
    return (t - dt.timedelta(days=t.weekday())).strftime("%Y-%m-%d")


def format_short_date(iso_str):
    d = dt.date.fromisoformat(iso_str)
    return f"{d.day}-{MONTHS_ES[d.month - 1]}"


def add_days_iso(iso_str, days):
    return (dt.date.fromisoformat(iso_str) + dt.timedelta(days=days)).strftime("%Y-%m-%d")


def format_week_date_range(monday_iso):
    return f"{format_short_date(monday_iso)} — {format_short_date(add_days_iso(monday_iso, 6))}"


def week_label_from_monday(monday_iso):
    return f"Semana {format_week_date_range(monday_iso)}"


def format_hours_str(hours):
    v = round(float(hours or 0), 2)
    return f"{int(v)}" if v == int(v) else f"{v:g}"


def mins_to_hhmm(total_min):
    return f"{int(total_min) // 60:02d}:{int(total_min) % 60:02d}"


def parse_raw_cell(raw_val, locked=False):
    clean = re.sub(r"\s+", " ", str(raw_val or "").strip())
    upper = clean.upper()
    if not clean or upper in ("L", "LIBRE"):
        return {"raw": "L" if upper in ("L", "LIBRE") else "", "base": "L" if upper in ("L", "LIBRE") else "", "is_at": False, "is_cap": False, "is_ot": False, "ot_hours": 0.0, "start_min": None, "end_min": None, "locked": locked}
    for kw, lbl in (("VAC", "VACACIONES"), ("SUSP", "SUSPEND"), ("INCAP", "INCAPACIDAD"), ("PERM", "PERMISO")):
        if kw in upper:
            return {"raw": lbl, "base": lbl, "is_at": False, "is_cap": False, "is_ot": False, "ot_hours": 0.0, "start_min": None, "end_min": None, "locked": True}
    is_at = bool(re.search(r"\bAT\b", upper))
    is_cap = bool(re.search(r"\bCAP\b", upper))
    ot_m = re.search(r"(?:\+\s*(\d+(?:\.\d+)?)\s*H?\s*)?\b(?:ST|OT)\b", upper)
    is_ot = bool(ot_m)
    ot_hours = float(ot_m.group(1)) if (ot_m and ot_m.group(1)) else 0.0
    m = re.search(r"(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})", upper)
    if m:
        sh, sm, eh, em = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
        s_min, e_min = sh * 60 + sm, eh * 60 + em
        if e_min <= s_min:
            e_min += 1440
        return {"raw": clean, "base": f"{sh:02d}:{sm:02d}-{eh:02d}:{em:02d}", "is_at": is_at, "is_cap": is_cap, "is_ot": is_ot, "ot_hours": ot_hours, "start_min": s_min, "end_min": e_min, "locked": locked}
    return {"raw": clean, "base": clean, "is_at": is_at, "is_cap": is_cap, "is_ot": is_ot, "ot_hours": ot_hours, "start_min": None, "end_min": None, "locked": locked}


def normalize_shift_code(code_str):
    m = re.search(r"(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})", str(code_str or "").strip())
    return f"{int(m.group(1)):02d}:{int(m.group(2)):02d}-{int(m.group(3)):02d}:{int(m.group(4)):02d}" if m else None


def format_cell_raw(base, is_at=False, is_cap=False, ot_hours=0.0):
    if not base or base in SPECIAL_STATES:
        return base or ""
    tags = []
    if is_at:
        tags.append("AT")
    if is_cap:
        tags.append("CAP")
    if float(ot_hours or 0) > 0:
        tags.append(f"+{format_hours_str(ot_hours)}h ST")
    return f"{base} {'/'.join(tags)}" if tags else base


def is_work_shift(c):
    return bool(c and c.get("base") and c["base"] not in SPECIAL_STATES and c.get("start_min") is not None)


def is_absence_state(c):
    return bool(c and c.get("base") in ("VACACIONES", "SUSPEND", "INCAPACIDAD", "PERMISO"))


def is_tech_no_at(shift_code):
    m = re.match(r"^(\d{1,2}):(\d{2})", str(shift_code or "").strip())
    return bool(m and int(m.group(1)) == 19 and int(m.group(2)) == 0)


def is_night_shift(c):
    return is_work_shift(c) and (c.get("start_min", 0) >= 1080 or c.get("start_min", 0) < 240)


def covers_shift_window(cell, target_shift):
    if not is_work_shift(cell):
        return False
    if cell["base"] == target_shift:
        return True
    p = parse_raw_cell(target_shift)
    return p["start_min"] is not None and cell["start_min"] <= p["start_min"] and cell["end_min"] >= p["end_min"]


def get_all_cargo_shifts(cfg):
    if not cfg:
        return []
    return list(dict.fromkeys(cfg.get("rotation_pool", []) + list(cfg.get("daily_targets", {}).keys()) + list(cfg.get("saturday_targets", {}).keys()) + list(cfg.get("sunday_targets", {}).keys())))


def get_shift_target_for_day(cfg, shift_code, day_idx):
    if not cfg:
        return 0
    if day_idx == 5 and shift_code in (cfg.get("saturday_targets") or {}):
        return int(cfg["saturday_targets"][shift_code])
    if day_idx == 6 and shift_code in (cfg.get("sunday_targets") or {}):
        return int(cfg["sunday_targets"][shift_code])
    return int(cfg.get("daily_targets", {}).get(shift_code, 0))


def get_total_cargo_target_for_day(cfg, day_idx):
    return sum(get_shift_target_for_day(cfg, s, day_idx) for s in get_all_cargo_shifts(cfg)) if cfg else 0


def get_enabled_pool(cfg):
    pool = cfg.get("rotation_pool", []) if cfg else []
    en = [s for s in pool if any(get_shift_target_for_day(cfg, s, d) > 0 for d in range(7))]
    return en if en else pool


def get_cell_colors(cell):
    base = (cell or {}).get("base", "")
    if not base:
        return ("#FFFFFF", "#94A3B8", "#CBD5E1")
    fixed = {"L": ("#C6B39A", "#800000", "#A89378"), "VACACIONES": ("#FEF3C7", "#92400E", "#D97706"), "SUSPEND": ("#DC2626", "#FFFFFF", "#991B1B"), "INCAPACIDAD": ("#E2E8F0", "#1E293B", "#94A3B8"), "PERMISO": ("#E2E8F0", "#1E293B", "#94A3B8")}
    if base in fixed:
        return fixed[base]
    if (cell or {}).get("is_at"):
        return ("#C850B0", "#000000", "#9E3889")
    prefixes = [("03:", ("#70AD47", "#800000", "#558733")), (("06:", "07:"), ("#B6C3B4", "#800000", "#92A390")), ("08:", ("#D9D9D9", "#000000", "#AEAEAE")), ("11:", ("#CC9900", "#800000", "#9E7600")), ("13:", ("#C850B0", "#800000", "#9E3889")), ("19:", ("#8E9FB4", "#800000", "#6C7F96")), ("20:", ("#25A9D8", "#800000", "#1885AD")), ("22:", ("#949494", "#7A0000", "#6E6E6E")), ("23:", ("#B6BE5F", "#800000", "#8E9640"))]
    for p, col in prefixes:
        if base.startswith(p):
            return col
    sm = (cell or {}).get("start_min")
    if sm is not None:
        h = sm // 60
        for lim, col in [(5, ("#70AD47", "#800000", "#558733")), (8, ("#B6C3B4", "#800000", "#92A390")), (10, ("#D9D9D9", "#000000", "#AEAEAE")), (13, ("#CC9900", "#800000", "#9E7600")), (18, ("#C850B0", "#800000", "#9E3889")), (20, ("#8E9FB4", "#800000", "#6C7F96")), (22, ("#25A9D8", "#800000", "#1885AD")), (23, ("#949494", "#7A0000", "#6E6E6E"))]:
            if h < lim:
                return col
        return ("#B6BE5F", "#800000", "#8E9640")
    return ("#E2E8F0", "#0F172A", "#94A3B8")


def get_novedad_badge_colors(tipo):
    return {"VACACIONES": ("#FEF3C7", "#92400E", "#FCD34D"), "SUSPEND": ("#FEE2E2", "#991B1B", "#FCA5A5"), "L": ("#FCE4D6", "#9A3412", "#FDBA74"), "INCAPACIDAD": ("#F3E8FF", "#6B21A8", "#D8B4FE")}.get(tipo, ("#E0F2FE", "#075985", "#7DD3FC"))


def seed_week():
    return {"id": "week_2026-10-26", "start_date": "2026-10-26", "label": week_label_from_monday("2026-10-26"), "assignments": {eid: [parse_raw_cell(x) for x in row] for eid, row in SEED_WEEK_RAW.items()}, "overtime_plans": []}


def init_state():
    defaults = [("employees", lambda: copy.deepcopy(SEED_EMPLOYEES)), ("weeks", list), ("active_week_idx", lambda: 0), ("rules", lambda: copy.deepcopy(DEFAULT_RULES)), ("scheduled_novedades", list), ("rerotate_offset", lambda: 0), ("preview_seed_offset", lambda: 0), ("preview_draft_week", lambda: None), ("preview_draft_sig", lambda: None), ("preview_dirty", lambda: False), ("undo_stack", list)]
    for k, fn in defaults:
        if k not in st.session_state:
            st.session_state[k] = fn()
    if "role_configs" not in st.session_state:
        st.session_state["role_configs"] = copy.deepcopy(DEFAULT_ROLE_CONFIGS)
    for c_name, def_cfg in DEFAULT_ROLE_CONFIGS.items():
        cfg = st.session_state["role_configs"].setdefault(c_name, copy.deepcopy(def_cfg))
        cfg.setdefault("overtime_enabled", def_cfg.get("overtime_enabled", True))
        cfg.setdefault("overtime_default_hours", def_cfg.get("overtime_default_hours", 4.0))
    for k, v in DEFAULT_RULES.items():
        st.session_state["rules"].setdefault(k, v)


def push_undo(label):
    stack = st.session_state["undo_stack"]
    stack.append({"label": label, "weeks": copy.deepcopy(st.session_state["weeks"]), "active_week_idx": st.session_state["active_week_idx"], "scheduled_novedades": copy.deepcopy(st.session_state["scheduled_novedades"])})
    if len(stack) > 15:
        stack.pop(0)


def pop_undo():
    stack = st.session_state["undo_stack"]
    if not stack:
        return None
    snap = stack.pop()
    st.session_state["weeks"] = snap["weeks"]
    st.session_state["active_week_idx"] = snap["active_week_idx"]
    st.session_state["scheduled_novedades"] = snap["scheduled_novedades"]
    st.session_state["preview_draft_week"] = None
    st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"] = False
    return snap["label"]


def sync_rule_callback(rule_key, src_key, mirror_key=None):
    val = st.session_state[src_key]
    st.session_state["rules"][rule_key] = val
    if mirror_key and mirror_key in st.session_state:
        st.session_state[mirror_key] = val


def sync_widget_state_to_configs():
    for cargo, cfg in st.session_state["role_configs"].items():
        for s in get_all_cargo_shifts(cfg):
            for key_pre, map_k in ((f"tgt_wk_{cargo}_{s}", "daily_targets"), (f"tgt_sat_{cargo}_{s}", "saturday_targets"), (f"tgt_sun_{cargo}_{s}", "sunday_targets")):
                if key_pre in st.session_state:
                    cfg.setdefault(map_k, {})[s] = int(st.session_state[key_pre])


def compute_employee_equity(history_weeks, employees):
    stats = {e["id"]: {"weekend_offs": 0, "night_shifts": 0, "at_shifts": 0, "total_offs": 0, "ot_hours": 0.0} for e in employees}
    for w in history_weeks or []:
        assigns = w.get("assignments", {})
        for e in employees:
            eid = e["id"]
            for d_idx, c in enumerate(assigns.get(eid, [])[:7]):
                if c.get("base") == "L":
                    stats[eid]["total_offs"] += 1
                    if d_idx in (5, 6):
                        stats[eid]["weekend_offs"] += 1
                if c.get("is_at"):
                    stats[eid]["at_shifts"] += 1
                if is_night_shift(c):
                    stats[eid]["night_shifts"] += 1
                if c.get("ot_hours"):
                    stats[eid]["ot_hours"] += float(c.get("ot_hours", 0.0))
        for ot in w.get("overtime_plans", []):
            eid, d_idx = ot.get("emp_id"), ot.get("day_idx", -1)
            row = assigns.get(eid, [])
            if eid in stats and not (0 <= d_idx < len(row) and row[d_idx].get("ot_hours")):
                stats[eid]["ot_hours"] += float(ot.get("hours", 0.0))
    return stats


def get_week_total_ot_hours(week):
    if not week:
        return 0.0
    plans = week.get("overtime_plans", [])
    if plans:
        return round(sum(float(p.get("hours", 0.0)) for p in plans), 2)
    return round(sum(float(c.get("ot_hours", 0.0) or 0.0) for r in week.get("assignments", {}).values() for c in r), 2)


def get_emp_week_ot_hours(week, emp_id):
    tot, seen = 0.0, set()
    for d_idx, c in enumerate(week.get("assignments", {}).get(emp_id, [])[:7]):
        h = float(c.get("ot_hours", 0.0) or 0.0)
        if h > 0:
            tot += h
            seen.add(d_idx)
    for ot in week.get("overtime_plans", []):
        if ot.get("emp_id") == emp_id and ot.get("day_idx") not in seen:
            tot += float(ot.get("hours", 0.0))
    return round(tot, 2)


def apply_overtime_plan_to_week(week, day_idx, cargo, shift_code, hours, emp_id="", mode="Solo marcar posición en ST", is_at=False):
    hours = round(float(hours), 2)
    if hours <= 0:
        raise ValueError("La cantidad de horas de sobretiempo debe ser mayor a 0.")
    new_week = copy.deepcopy(week)
    plans = new_week.setdefault("overtime_plans", [])
    prev_raw, prev_locked = "", False

    if emp_id:
        row = new_week["assignments"].setdefault(emp_id, [parse_raw_cell("") for _ in range(7)])
        cur_cell = row[day_idx]
        prev_raw, prev_locked = cur_cell.get("raw", ""), bool(cur_cell.get("locked", False))
        if is_absence_state(cur_cell) and mode != "Solo marcar posición en ST":
            raise ValueError(f"El colaborador tiene novedad ({cur_cell.get('base')}) ese día.")
        target_p = parse_raw_cell(shift_code)
        dur_min = int(round(hours * 60))

        if mode == "Extender turno después":
            if not is_work_shift(cur_cell):
                raise ValueError("Para extender después, el colaborador debe tener un turno asignado ese día.")
            new_base = f"{mins_to_hhmm(cur_cell['start_min'])}-{mins_to_hhmm(cur_cell['end_min'] + dur_min)}"
            row[day_idx] = parse_raw_cell(format_cell_raw(new_base, cur_cell.get("is_at", False) or is_at, cur_cell.get("is_cap", False), float(cur_cell.get("ot_hours", 0.0)) + hours), locked=True)
        elif mode == "Extender turno antes":
            if not is_work_shift(cur_cell):
                raise ValueError("Para extender antes, el colaborador debe tener un turno asignado ese día.")
            ns = cur_cell["start_min"] - dur_min
            if ns < 0:
                raise ValueError("El inicio al extender antes cruza la medianoche anterior. Usa 'Extender turno después' en el día previo o 'Día Libre / Turno extra'.")
            new_base = f"{mins_to_hhmm(ns)}-{mins_to_hhmm(cur_cell['end_min'])}"
            row[day_idx] = parse_raw_cell(format_cell_raw(new_base, cur_cell.get("is_at", False) or is_at, cur_cell.get("is_cap", False), float(cur_cell.get("ot_hours", 0.0)) + hours), locked=True)
        elif mode == "Día Libre / Turno extra":
            new_base = f"{mins_to_hhmm(target_p['start_min'])}-{mins_to_hhmm(target_p['start_min'] + dur_min)}" if target_p["start_min"] is not None else shift_code
            row[day_idx] = parse_raw_cell(format_cell_raw(new_base, is_at=is_at, is_cap=False, ot_hours=hours), locked=True)

    plans.append({"id": f"ot_{day_idx}_{dt.datetime.now().timestamp()}", "day_idx": int(day_idx), "cargo": cargo, "shift_code": shift_code, "hours": hours, "emp_id": emp_id or "", "mode": mode, "is_at": bool(is_at), "prev_raw": prev_raw, "prev_locked": prev_locked})
    return new_week


def remove_overtime_plan_from_week(week, ot_id):
    new_week = copy.deepcopy(week)
    plans = new_week.get("overtime_plans", [])
    target_ot = next((p for p in plans if p["id"] == ot_id), None)
    new_week["overtime_plans"] = [p for p in plans if p["id"] != ot_id]
    if target_ot and target_ot.get("emp_id") and target_ot.get("mode") != "Solo marcar posición en ST":
        eid, d_idx = target_ot["emp_id"], int(target_ot["day_idx"])
        still = any(p.get("emp_id") == eid and int(p.get("day_idx", -1)) == d_idx and p.get("mode") != "Solo marcar posición en ST" for p in new_week["overtime_plans"])
        if not still and eid in new_week["assignments"] and 0 <= d_idx < 7:
            new_week["assignments"][eid][d_idx] = parse_raw_cell(target_ot.get("prev_raw", ""), locked=bool(target_ot.get("prev_locked", False)))
    return new_week


def apply_novedad_to_week(week, nov):
    sd, ns, ne = dt.date.fromisoformat(week["start_date"]), dt.date.fromisoformat(nov["start_date"]), dt.date.fromisoformat(nov["end_date"])
    nw = copy.deepcopy(week)
    applied = 0
    for d in range(7):
        if ns <= sd + dt.timedelta(days=d) <= ne:
            nw["assignments"].setdefault(nov["emp_id"], [parse_raw_cell("") for _ in range(7)])[d] = parse_raw_cell(nov["tipo"], locked=True)
            applied += 1
    return nw, applied


def get_rest_hours_gap(prev_c, next_c):
    return round((next_c["start_min"] + 1440 - prev_c["end_min"]) / 60.0, 1) if is_work_shift(prev_c) and is_work_shift(next_c) else None


def get_rest_hours_between_days(c_before, d_before, c_after, d_after):
    if not is_work_shift(c_before) or not is_work_shift(c_after):
        return None
    return round((d_after * 1440 + c_after["start_min"] - (d_before * 1440 + c_before["end_min"])) / 60.0, 1)


def is_transition_valid(prev_s, prev_off, cand_s, cand_d, crossed_off, rules):
    if not prev_s:
        return True
    wp, wn = parse_raw_cell(prev_s), parse_raw_cell(cand_s)
    if wp["start_min"] is None or wn["start_min"] is None:
        return True
    rest_h = (cand_d * 1440 + wn["start_min"] - (prev_off * 1440 + wp["end_min"])) / 60.0
    return rest_h >= (rules["min_rest_off"] if crossed_off else rules["min_rest_between"])


def check_range_fit(row, prev_row, start_d, end_d, cand_shift, rules):
    prev_s, prev_off, prev_crossed = None, start_d - 1, False
    for k in range(start_d - 1, -1, -1):
        c = row[k]
        if c.get("base") == "L":
            prev_crossed = True
            continue
        if is_work_shift(c):
            prev_s, prev_off = c["base"], k
        break
    if not prev_s and prev_row and len(prev_row) == 7:
        for k in range(6, -1, -1):
            c = prev_row[k]
            if c.get("base") == "L":
                prev_crossed = True
                continue
            if is_work_shift(c):
                prev_s, prev_off = c["base"], k - 7
            break
    if not is_transition_valid(prev_s, prev_off, cand_shift, start_d, prev_crossed, rules):
        return False

    next_s, next_off, next_crossed = None, end_d + 1, False
    for k in range(end_d + 1, 7):
        c = row[k]
        if c.get("base") == "L":
            next_crossed = True
            continue
        if is_work_shift(c):
            next_s, next_off = c["base"], k
        break
    return not (next_s and not is_transition_valid(cand_shift, end_d, next_s, next_off, next_crossed, rules))


def preserves_rotation_across_off(row, prev_row, start_d, end_d, cand_shift, rules):
    if not rules.get("rotate_after_off", True):
        return True
    saw_before, shift_before = False, None
    for k in range(start_d - 1, -1, -1):
        c = row[k]
        if c.get("base") == "L":
            saw_before = True
            continue
        if is_work_shift(c) and saw_before:
            shift_before = c["base"]
        break
    if not shift_before and saw_before and prev_row and len(prev_row) == 7:
        for k in range(6, -1, -1):
            c = prev_row[k]
            if c.get("base") == "L":
                continue
            if is_work_shift(c):
                shift_before = c["base"]
            break
    if start_d == 0 and prev_row and len(prev_row) == 7 and prev_row[6].get("base") == "L":
        for k in range(5, -1, -1):
            if is_work_shift(prev_row[k]):
                shift_before = prev_row[k]["base"]
                break
    if shift_before and shift_before == cand_shift:
        return False

    saw_after, shift_after = False, None
    for k in range(end_d + 1, 7):
        c = row[k]
        if c.get("base") == "L":
            saw_after = True
            continue
        if is_work_shift(c) and saw_after:
            shift_after = c["base"]
        break
    return not (saw_after and shift_after and shift_after == cand_shift)


def get_shift_coverage_for_day(week, employees, role_configs, cargo, shift_code, day_idx):
    active_emps = [e for e in employees if e["activo"]]
    cargo_emps = [e for e in active_emps if e["cargo"] == cargo]
    target = get_shift_target_for_day(role_configs.get(cargo, {}), shift_code, day_idx)

    if cargo == "Técnico de Operaciones":
        if is_tech_no_at(shift_code):
            assigned = sum(1 for e in cargo_emps if covers_shift_window((week["assignments"].get(e["id"], [{}] * 7))[day_idx], shift_code))
        else:
            assigned = sum(1 for e in active_emps if covers_shift_window((week["assignments"].get(e["id"], [{}] * 7))[day_idx], shift_code) and (e["cargo"] == "Técnico de Operaciones" or (week["assignments"].get(e["id"], [{}] * 7))[day_idx].get("is_at")))
    else:
        assigned = sum(1 for e in cargo_emps if covers_shift_window((week["assignments"].get(e["id"], [{}] * 7))[day_idx], shift_code))

    ot_entries = [p for p in week.get("overtime_plans", []) if int(p.get("day_idx", -1)) == day_idx and p.get("cargo") == cargo and p.get("shift_code") == shift_code]
    return {"target": target, "assigned": assigned, "missing": max(0, target - assigned), "ot_entries": ot_entries, "ot_hours": round(sum(float(p.get("hours", 0.0)) for p in ot_entries), 2)}


def compute_uncovered_tasks(week, employees, role_configs):
    uncovered = []
    for cargo in CARGOS_ORDEN:
        cfg = role_configs.get(cargo)
        if not cfg:
            continue
        for d in range(7):
            for s in get_all_cargo_shifts(cfg):
                cov = get_shift_coverage_for_day(week, employees, role_configs, cargo, s, d)
                if cov["target"] > 0 and cov["assigned"] < cov["target"]:
                    uncovered.append({"cargo": cargo, "day_idx": d, "day_name": DAYS_ES[d], "shift_code": s, **cov})
    return uncovered


def get_daily_tech_coverage(week, employees, role_configs):
    tech_cfg = role_configs.get("Técnico de Operaciones", {})
    active_emps = [e for e in employees if e["activo"]]
    results = []
    for d in range(7):
        for s in get_all_cargo_shifts(tech_cfg):
            target = get_shift_target_for_day(tech_cfg, s, d)
            no_at = is_tech_no_at(s)
            direct, at_m = [], []
            for e in active_emps:
                cell = (week["assignments"].get(e["id"], [{}] * 7))[d]
                if not covers_shift_window(cell, s):
                    continue
                item = {"id": e["id"], "codigo": e["codigo"], "nombre": e["nombre"], "cargo": e["cargo"], "raw": cell.get("raw", ""), "is_at": cell.get("is_at", False), "is_cap": cell.get("is_cap", False)}
                if e["cargo"] == "Técnico de Operaciones":
                    direct.append(item)
                elif not no_at and cell.get("is_at"):
                    at_m.append(item)
            tot = len(direct) + len(at_m)
            results.append({"day_idx": d, "day_name": DAYS_ES[d], "short_day": SHORT_DAYS_ES[d], "shift_code": s, "no_at": no_at, "target": target, "direct_members": direct, "at_members": at_m, "total_assigned": tot, "missing": max(0, target - tot)})
    return results


def validate_schedule(week, employees, role_configs, rules, prev_week=None):
    issues = []
    for emp in [e for e in employees if e["activo"]]:
        row = week["assignments"].get(emp["id"], [])
        if len(row) < 7:
            continue
        prev_row = prev_week["assignments"].get(emp["id"], []) if prev_week else []
        has_prev = len(prev_row) == 7

        for d in range(7):
            cur = row[d]
            if not is_work_shift(cur):
                continue
            pw, p_off, crossed, stopped = None, None, False, False
            for k in range(d - 1, -1, -1):
                c = row[k]
                if c.get("base") == "L":
                    crossed = True
                    continue
                if is_work_shift(c):
                    pw, p_off = c, k
                else:
                    stopped = True
                break
            if pw is None and not stopped and has_prev:
                for k in range(6, -1, -1):
                    c = prev_row[k]
                    if c.get("base") == "L":
                        crossed = True
                        continue
                    if is_work_shift(c):
                        pw, p_off = c, k - 7
                    break
            if pw is not None:
                gap_h = get_rest_hours_between_days(pw, p_off, cur, d)
                if gap_h is not None:
                    if crossed and gap_h < rules["min_rest_off"]:
                        ed = d - 1 if d > 0 else 0
                        issues.append({"type": "REST_DAY_OFF", "emp_id": emp["id"], "day_idx": ed, "msg": f"{DAYS_ES[ed]}→{DAYS_ES[d]}: {emp['nombre']} ({emp['codigo']}): {gap_h}h tras L (mín. {rules['min_rest_off']}h)."})
                    elif not crossed and gap_h < rules["min_rest_between"]:
                        issues.append({"type": "REST_12H", "emp_id": emp["id"], "day_idx": d, "msg": f"{DAYS_ES[d]}: {emp['nombre']} ({emp['codigo']}): {gap_h}h entre {pw['base']} y {cur['base']} (mín. {rules['min_rest_between']}h)."})

        if sum(1 for c in row if is_absence_state(c)) < 5:
            comb = (prev_row + row) if has_prev else row
            off_base = 7 if has_prev else 0
            run, alerted = 0, False
            for idx_c, c in enumerate(comb):
                if is_work_shift(c):
                    run += 1
                    if idx_c >= off_base and run > rules["max_consecutive"] and not alerted:
                        dc = idx_c - off_base
                        issues.append({"type": "WORK_STREAK", "emp_id": emp["id"], "day_idx": dc, "msg": f"{DAYS_ES[dc]}: {emp['nombre']} ({emp['codigo']}) lleva {run} días seguidos sin descanso (máx. {rules['max_consecutive']})."})
                        alerted = True
                elif c.get("base") == "L":
                    if idx_c >= off_base and 0 < run < rules["min_work_between_off"] and (idx_c - run - 1) >= 0 and comb[idx_c - run - 1].get("base") == "L":
                        dc = idx_c - off_base
                        issues.append({"type": "WORK_STREAK", "emp_id": emp["id"], "day_idx": dc, "msg": f"{DAYS_ES[dc]}: {emp['nombre']} ({emp['codigo']}) solo trabajó {run} días antes de su L (mín. {rules['min_work_between_off']})."})
                    run = 0
                else:
                    run = 0

    for u in compute_uncovered_tasks(week, employees, role_configs):
        if u["cargo"] == "Técnico de Operaciones":
            issues.append({"type": "UNCOVERED_TECH", "emp_id": None, "day_idx": u["day_idx"], "msg": f"{u['day_name']}: Faltan {u['missing']} Técnico(s) en {u['shift_code']}" + (" (solo Técnico directo, sin AT)." if is_tech_no_at(u["shift_code"]) else ".")})
        else:
            issues.append({"type": "UNCOVERED_ROLE", "emp_id": None, "day_idx": u["day_idx"], "msg": f"{u['day_name']}: {u['cargo']} — falta(n) {u['missing']} en {u['shift_code']} ({u['assigned']}/{u['target']})."})
    return issues


def auto_assign_at(week, employees, role_configs, rules, prev_week=None, equity_stats=None):
    nw = copy.deepcopy(week)
    active_emps = [e for e in employees if e["activo"]]
    avoid_cap, use_eq, eq = bool(rules.get("avoid_at_on_cap", True)), bool(rules.get("use_equity", True)), (equity_stats or {})

    for e in active_emps:
        if e["cargo"] != "Técnico de Operaciones":
            row = nw["assignments"].get(e["id"], [])
            for d in range(min(7, len(row))):
                if row[d].get("is_at") and not row[d].get("locked"):
                    row[d] = parse_raw_cell(format_cell_raw(row[d]["base"], False, row[d].get("is_cap", False), row[d].get("ot_hours", 0.0)))

    tech_cfg = role_configs.get("Técnico de Operaciones", {})
    cands = [e for e in active_emps if e["puede_at"] and e["cargo"] in ("Analista de Operaciones", "Auxiliar de Operaciones")]
    cnt = 0
    for d in range(7):
        for s in get_all_cargo_shifts(tech_cfg):
            if is_tech_no_at(s):
                continue
            target = get_shift_target_for_day(tech_cfg, s, d)
            if target <= 0:
                continue
            covered = sum(1 for e in active_emps if covers_shift_window(nw["assignments"].get(e["id"], [{}] * 7)[d], s) and (e["cargo"] == "Técnico de Operaciones" or nw["assignments"].get(e["id"], [{}] * 7)[d].get("is_at")))
            while covered < target:
                same = []
                for e in cands:
                    row = nw["assignments"].get(e["id"], [])
                    if len(row) == 7 and not (row[d].get("locked") or is_absence_state(row[d]) or row[d].get("base") == "L" or row[d].get("is_at") or (avoid_cap and row[d].get("is_cap"))) and row[d].get("base") == s:
                        at_l = sum(1 for x in row if x.get("is_at"))
                        same.append(((eq.get(e["id"], {}).get("at_shifts", 0) if use_eq else 0) + at_l, at_l, 0 if e["cargo"] == "Auxiliar de Operaciones" else 1, e))
                if same:
                    same.sort(key=lambda t: (t[0], t[1], t[2]))
                    ch = same[0][3]
                    r = nw["assignments"][ch["id"]]
                    r[d] = parse_raw_cell(format_cell_raw(s, True, r[d].get("is_cap", False), r[d].get("ot_hours", 0.0)))
                    covered += 1
                    cnt += 1
                    continue

                flex = []
                for e in cands:
                    row = nw["assignments"].get(e["id"], [])
                    if len(row) < 7 or row[d].get("locked") or is_absence_state(row[d]) or row[d].get("base") == "L" or row[d].get("is_at") or not is_work_shift(row[d]) or (avoid_cap and row[d].get("is_cap")):
                        continue
                    own_s = row[d]["base"]
                    own_t = get_shift_target_for_day(role_configs.get(e["cargo"], {}), own_s, d)
                    own_c = sum(1 for e2 in active_emps if e2["cargo"] == e["cargo"] and covers_shift_window(nw["assignments"].get(e2["id"], [{}] * 7)[d], own_s))
                    prev_r = prev_week["assignments"].get(e["id"]) if prev_week else None
                    if own_c > own_t and check_range_fit(row, prev_r, d, d, s, rules) and preserves_rotation_across_off(row, prev_r, d, d, s, rules):
                        at_l = sum(1 for x in row if x.get("is_at"))
                        flex.append((-(own_c - own_t), (eq.get(e["id"], {}).get("at_shifts", 0) if use_eq else 0) + at_l, at_l, 0 if e["cargo"] == "Auxiliar de Operaciones" else 1, e))
                if flex:
                    flex.sort(key=lambda t: (t[0], t[1], t[2], t[3]))
                    ch = flex[0][4]
                    r = nw["assignments"][ch["id"]]
                    r[d] = parse_raw_cell(format_cell_raw(s, True, r[d].get("is_cap", False), r[d].get("ot_hours", 0.0)))
                    covered += 1
                    cnt += 1
                    continue
                break
    return nw, cnt


def generate_next_week(base_week, employees, role_configs, rules, override_start_iso=None, existing_target=None, scheduled_novedades=None, is_same_week_baseline=False, seed_offset=0, history_weeks=None):
    next_start = override_start_iso or add_days_iso(base_week["start_date"], 7)
    next_start_dt = dt.date.fromisoformat(next_start)
    next_end_dt = next_start_dt + dt.timedelta(days=6)
    seed_offset = max(0, int(seed_offset or 0))
    use_eq = bool(rules.get("use_equity", True))
    eq_stats = compute_employee_equity(history_weeks, employees) if use_eq else {}

    nw = {"id": f"week_{next_start}", "start_date": next_start, "label": week_label_from_monday(next_start), "assignments": {}, "overtime_plans": []}

    for emp in employees:
        eid = emp["id"]
        row = [copy.deepcopy(c) if (c.get("locked") or is_absence_state(c)) else parse_raw_cell("") for c in existing_target["assignments"][eid]] if (existing_target and eid in existing_target["assignments"]) else [parse_raw_cell("") for _ in range(7)]
        for nov in (scheduled_novedades or []):
            if nov["emp_id"] != eid:
                continue
            ns, ne = dt.date.fromisoformat(nov["start_date"]), dt.date.fromisoformat(nov["end_date"])
            if ne >= next_start_dt and ns <= next_end_dt:
                for d in range(7):
                    if ns <= next_start_dt + dt.timedelta(days=d) <= ne:
                        row[d] = parse_raw_cell(nov["tipo"], locked=True)
        nw["assignments"][eid] = row

    def get_rot(cargo, cur_s, step=1):
        pool = get_enabled_pool(role_configs.get(cargo, {}))
        if not pool:
            return cur_s
        if cur_s in pool:
            return pool[(pool.index(cur_s) + step) % len(pool)]
        return next((p for p in pool if p != cur_s), pool[0])

    def cnt_shift(cargo, d, sc):
        return sum(1 for e in employees if e["activo"] and e["cargo"] == cargo and len(nw["assignments"].get(e["id"], [])) == 7 and covers_shift_window(nw["assignments"][e["id"]][d], sc))

    def cnt_active(cargo, d):
        return sum(1 for e in employees if e["activo"] and e["cargo"] == cargo and len(nw["assignments"].get(e["id"], [])) == 7 and is_work_shift(nw["assignments"][e["id"]][d]))

    def pick_best(cargo, days, prev_r, row, pref, eid, avoid=None, strict=False, tb=0):
        cfg = role_configs.get(cargo, {})
        pool = get_enabled_pool(cfg)
        if not pool or not days:
            return pref
        def fits(s):
            sim = copy.deepcopy(row)
            for d in days:
                if sim[d].get("locked") or is_absence_state(sim[d]) or sim[d].get("base") == "L":
                    continue
                if not check_range_fit(sim, prev_r, d, d, s, rules):
                    return False
                sim[d] = parse_raw_cell(s)
            return True
        cp = [s for s in pool if s != avoid] if (strict and avoid and any(s != avoid for s in pool)) else pool
        vs = [s for s in cp if fits(s)] or [s for s in pool if fits(s)] or cp
        rs = tb % len(vs) if tb > 0 else 0
        valid = vs if rs == 0 else (vs[rs:] + vs[:rs])
        emp_n = eq_stats.get(eid, {}).get("night_shifts", 0) if use_eq else 0
        best_s, best_sc = valid[0], -10**9
        for s in valid:
            sc = 0
            for d in days:
                t, cur = get_shift_target_for_day(cfg, s, d), cnt_shift(cargo, d, s)
                sc += (-160 if t <= 0 else (260 + (t - cur) * 50 + (450 if cargo == "Técnico de Operaciones" and is_tech_no_at(s) else 0)) if cur < t else -90 * (cur - t + 1))
            if s == pref:
                sc += 120
            if avoid and s == avoid:
                sc -= 2000 if strict else 180
            if cargo == "Técnico de Operaciones" and is_tech_no_at(s):
                sc += 25
            if use_eq and is_night_shift(parse_raw_cell(s)):
                sc -= emp_n * 8
            if sc > best_sc:
                best_sc, best_s = sc, s
        return best_s

    for cargo in CARGOS_ORDEN:
        cfg = role_configs.get(cargo, {})
        pool = get_enabled_pool(cfg)
        base_emps = [e for e in employees if e["activo"] and e["cargo"] == cargo]
        if not pool or not base_emps:
            continue
        er = seed_offset % len(base_emps)
        c_emps = base_emps if er == 0 else (base_emps[er:] + base_emps[:er])
        min_w, max_c = rules["min_work_between_off"], rules["max_consecutive"]
        avg_wknd = sum(eq_stats.get(e["id"], {}).get("weekend_offs", 0) for e in c_emps) / len(c_emps) if use_eq else 0

        for idx_e, emp in enumerate(c_emps):
            eid = emp["id"]
            base_r = base_week["assignments"].get(eid, [parse_raw_cell("") for _ in range(7)])
            prev_r = None if is_same_week_baseline else base_r
            row = nw["assignments"][eid]
            if sum(1 for c in row if is_absence_state(c)) >= 5:
                continue
            prev_sun = prev_r[6] if (prev_r and len(prev_r) == 7) else parse_raw_cell("")
            lwc = next((c for c in reversed(prev_r) if is_work_shift(c)), None) if prev_r else next((c for c in base_r if is_work_shift(c)), None)
            last_w = lwc["base"] if lwc else pool[(idx_e + seed_offset) % len(pool)]
            streak = 0
            if prev_r:
                for c in reversed(prev_r):
                    if is_work_shift(c):
                        streak += 1
                    else:
                        break

            off_day = next((i for i, c in enumerate(row) if c.get("locked") and c.get("base") == "L"), None)
            if off_day is None and not any(is_absence_state(c) or c.get("base") == "L" for c in row):
                ex_off = next((i for i, c in enumerate(base_r) if c.get("base") == "L"), -1) if is_same_week_baseline else -1
                if is_same_week_baseline and ex_off != -1 and seed_offset == 0:
                    off_day = ex_off
                else:
                    b_id = max(0, min(6, max_c - 1 - streak)) if prev_r else ((ex_off + seed_offset) % 7 if ex_off != -1 else (idx_e + seed_offset) % 7)
                    mn_a, mx_a = (max(0, min_w - streak) if prev_r else 0), (min(6, max_c - streak) if prev_r else 6)
                    span = max(1, mx_a - mn_a + 1)
                    ideal = mn_a + ((b_id - mn_a + seed_offset) % span) if (prev_r and seed_offset > 0) else b_id
                    cands = [d for d in range(mn_a, mx_a + 1) if not row[d].get("locked") and not is_absence_state(row[d])] or [d for d in range(7) if not row[d].get("locked") and not is_absence_state(row[d])]
                    if cands:
                        cap, off_day, b_sc = len(c_emps), cands[0], -10**9
                        emp_wk = eq_stats.get(eid, {}).get("weekend_offs", 0) if use_eq else 0
                        for cd in cands:
                            dts = get_total_cargo_target_for_day(cfg, cd)
                            sc = (-700 if (cap - 1 < dts or cnt_active(cargo, cd) <= dts) else 0) - abs(cd - ideal) * 20 - sum(1 for o in c_emps if nw["assignments"][o["id"]][cd].get("base") == "L") * 120 - (40 if cd == 5 and dts >= cap else 0) + ((avg_wknd - emp_wk) * 55 if (use_eq and cd in (5, 6)) else 0) - (15 if (is_same_week_baseline and seed_offset > 0 and cd == ex_off) else 0)
                            if sc > b_sc:
                                b_sc, off_day = sc, cd
            if off_day is not None and not row[off_day].get("locked"):
                row[off_day] = parse_raw_cell("L")

            if rules["rotate_after_off"] and off_day is not None:
                pre_d = [d for d in range(0, off_day) if not row[d].get("locked") and not is_absence_state(row[d]) and row[d].get("base") != "L"]
                pre_s = last_w
                if pre_d:
                    if is_same_week_baseline:
                        pref = get_rot(cargo, last_w, seed_offset) if seed_offset > 0 else (last_w if last_w in pool else pool[0])
                        pre_s = pick_best(cargo, pre_d, None, row, pref, eid, None, False, seed_offset)
                    elif prev_sun.get("base") == "L":
                        pre_s = pick_best(cargo, pre_d, prev_r, row, get_rot(cargo, last_w, 1 + (seed_offset % max(1, len(pool) - 1))), eid, last_w, True, seed_offset)
                    else:
                        sw = prev_sun["base"] if is_work_shift(prev_sun) else last_w
                        need = sum((1 if cnt_shift(cargo, d, sw) < get_shift_target_for_day(cfg, sw, d) else -1) for d in pre_d)
                        pre_s = sw if (sw in pool and need > 0 and all(check_range_fit(row, prev_r, d, d, sw, rules) for d in pre_d)) else pick_best(cargo, pre_d, prev_r, row, sw, eid, None, False, seed_offset)
                    for d in pre_d:
                        row[d] = parse_raw_cell(pre_s)
                post_d = [d for d in range(off_day + 1, 7) if not row[d].get("locked") and not is_absence_state(row[d]) and row[d].get("base") != "L"]
                if post_d:
                    bbl = pre_s if pre_d else last_w
                    post_s = pick_best(cargo, post_d, prev_r, row, get_rot(cargo, bbl, 1 + (seed_offset % max(1, len(pool) - 1))), eid, bbl, True, seed_offset)
                    for d in post_d:
                        row[d] = parse_raw_cell(post_s)
            else:
                wd = [d for d in range(7) if not row[d].get("locked") and not is_absence_state(row[d]) and row[d].get("base") != "L"]
                ch = pick_best(cargo, wd, prev_r, row, get_rot(cargo, last_w, 1 + (seed_offset % max(1, len(pool)))), eid, last_w if rules["rotate_after_off"] else None, bool(rules["rotate_after_off"]), seed_offset)
                for d in wd:
                    row[d] = parse_raw_cell(ch)

        s_all = get_all_cargo_shifts(cfg)
        for d in range(7):
            for u_s in [s for s in s_all if get_shift_target_for_day(cfg, s, d) > 0 and cnt_shift(cargo, d, s) < get_shift_target_for_day(cfg, s, d)]:
                while cnt_shift(cargo, d, u_s) < get_shift_target_for_day(cfg, u_s, d):
                    moved = False
                    over = sorted([s for s in s_all if s != u_s and cnt_shift(cargo, d, s) > get_shift_target_for_day(cfg, s, d)], key=lambda s: -(cnt_shift(cargo, d, s) - get_shift_target_for_day(cfg, s, d)))
                    for span_mode in (True, False):
                        for o_s in over:
                            for emp in c_emps:
                                r = nw["assignments"][emp["id"]]
                                if r[d].get("locked") or r[d].get("base") != o_s:
                                    continue
                                ed = d
                                if span_mode:
                                    while ed + 1 < 7 and not r[ed + 1].get("locked") and r[ed + 1].get("base") == o_s and cnt_shift(cargo, ed + 1, u_s) < get_shift_target_for_day(cfg, u_s, ed + 1) and cnt_shift(cargo, ed + 1, o_s) > get_shift_target_for_day(cfg, o_s, ed + 1):
                                        ed += 1
                                    if ed == d:
                                        continue
                                epr = None if is_same_week_baseline else base_week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)])
                                if check_range_fit(r, epr, d, ed, u_s, rules) and preserves_rotation_across_off(r, epr, d, ed, u_s, rules):
                                    for dd in range(d, ed + 1):
                                        r[dd] = parse_raw_cell(u_s)
                                    moved = True
                                    break
                            if moved:
                                break
                        if moved:
                            break
                    if not moved:
                        break

        for dd in range(7):
            while cnt_active(cargo, dd) < get_total_cargo_target_for_day(cfg, dd):
                reb = False
                sur = sorted([ds for ds in range(7) if ds != dd and cnt_active(cargo, ds) > get_total_cargo_target_for_day(cfg, ds)], key=lambda x: -(cnt_active(cargo, x) - get_total_cargo_target_for_day(cfg, x)))
                if not sur:
                    break
                for emp in c_emps:
                    r = nw["assignments"][emp["id"]]
                    if r[dd].get("base") != "L" or r[dd].get("locked"):
                        continue
                    epr = None if is_same_week_baseline else base_week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)])
                    sp = 0
                    if epr:
                        for cp in reversed(epr):
                            if is_work_shift(cp):
                                sp += 1
                            else:
                                break
                    for ds in sur:
                        if r[ds].get("locked") or not is_work_shift(r[ds]) or (epr is not None and not (min_w <= (sp + ds) <= max_c)):
                            continue
                        for cs in ([s for s in s_all if cnt_shift(cargo, dd, s) < get_shift_target_for_day(cfg, s, dd)] or pool):
                            sim = copy.deepcopy(r)
                            sim[ds], sim[dd] = parse_raw_cell("L"), parse_raw_cell(cs)
                            if check_range_fit(sim, epr, dd, dd, cs, rules):
                                r[ds], r[dd] = parse_raw_cell("L"), parse_raw_cell(cs)
                                reb = True
                                break
                        if reb:
                            break
                    if reb:
                        break
                if not reb:
                    break

    at_c = 0
    if rules.get("auto_assign_at", True):
        nw, at_c = auto_assign_at(nw, employees, role_configs, rules, None if is_same_week_baseline else base_week, eq_stats)
    return nw, at_c


def trigger_rerotate_active_week(employees, role_configs, rules):
    weeks = st.session_state["weeks"]
    if not weeks:
        return None, 0
    push_undo("Re-rotar semana activa")
    idx = min(st.session_state["active_week_idx"], len(weeks) - 1)
    cur_w, prev_w = weeks[idx], (weeks[idx - 1] if idx > 0 else None)
    off = int(st.session_state.get("rerotate_offset", 0)) + 1
    st.session_state["rerotate_offset"] = off
    reg, at_c = generate_next_week(prev_w if prev_w else cur_w, employees, role_configs, rules, override_start_iso=cur_w["start_date"], existing_target=cur_w, scheduled_novedades=st.session_state["scheduled_novedades"], is_same_week_baseline=(prev_w is None), seed_offset=off, history_weeks=weeks[:idx])
    st.session_state["weeks"][idx] = reg
    return reg, at_c


def analyze_rotation(curr_w, prev_w, employees, role_configs, rules):
    rows = []
    for emp in employees:
        if not emp["activo"]:
            continue
        cc = curr_w["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)])
        pc = prev_w["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)]) if prev_w else []
        po = next((i for i in range(6, -1, -1) if pc and pc[i].get("base") == "L"), None)
        co = next((i for i, c in enumerate(cc) if c.get("base") == "L"), None)
        comb = (pc + cc) if pc else cc
        dbo = ((6 - po) + co) if (pc and co is not None and po is not None) else None
        if dbo is None and co is not None:
            dbo = 0
            for i in range(co - 1, -1, -1):
                if is_work_shift(cc[i]):
                    dbo += 1
                else:
                    break
        rh = None
        if co is not None:
            go = (len(pc) + co) if pc else co
            bi, ai = go - 1, go + 1
            while bi >= 0 and comb[bi].get("base") == "L":
                bi -= 1
            while ai < len(comb) and comb[ai].get("base") == "L":
                ai += 1
            if bi >= 0 and ai < len(comb) and is_work_shift(comb[bi]) and is_work_shift(comb[ai]):
                rh = get_rest_hours_between_days(comb[bi], bi, comb[ai], ai)
        mseq, run = 0, 0
        for c in comb:
            run = (run + 1) if is_work_shift(c) else 0
            mseq = max(mseq, run)
        off_ok = True if dbo is None else (rules["min_work_between_off"] <= dbo <= rules["max_consecutive"])
        rest_ok = True if rh is None else (rh >= rules["min_rest_off"])
        rs, rd = "NO_PREV", "Sin semana previa"
        if sum(1 for c in cc if is_absence_state(c)) >= 5:
            rs, rd = "ABSENCE", "Novedad (Vacaciones / Suspensión)"
        elif pc:
            pl = next((c["base"] for c in reversed(pc) if is_work_shift(c)), None)
            if co is not None:
                bl = next((cc[i]["base"] for i in range(co - 1, -1, -1) if is_work_shift(cc[i])), pl)
                al = next((cc[i]["base"] for i in range(co + 1, 7) if is_work_shift(cc[i])), None)
                if bl and al and bl != al:
                    rs, rd = "ROTATED_AFTER_L", f"Rotó tras L ({DAYS_ES[co]}): {bl} → {al}"
                elif bl and al:
                    rs, rd = "SAME_SHIFT", f"Mantuvo {bl} tras L ({DAYS_ES[co]})"
                elif pl and bl and pl != bl:
                    rs, rd = "ROTATED_ON_MONDAY", f"Rotó desde inicio: {pl} → {bl}"
                elif bl:
                    rs, rd = "SAME_SHIFT", f"Mantuvo {bl} (L el domingo)"
            else:
                fc = next((c["base"] for c in cc if is_work_shift(c)), None)
                if pl and fc and pl != fc:
                    rs, rd = "ROTATED_ON_MONDAY", f"Rotó desde inicio: {pl} → {fc}"
                elif fc:
                    rs, rd = "SAME_SHIFT", f"Mantuvo {fc}"
        rows.append({"emp": emp, "prev_cells": pc, "curr_cells": cc, "prev_off": po, "curr_off": co, "days_before_off": dbo, "rest_hours": rh, "max_seq": mseq, "off_ok": off_ok, "rest_ok": rest_ok, "rot_status": rs, "rot_detail": rd})
    return rows


def get_prev_ref_summary(emp_id, curr_w, prev_w, active_row, rules):
    if not prev_w:
        return ("—", "Primera semana")
    pr = prev_w["assignments"].get(emp_id, [parse_raw_cell("") for _ in range(7)])
    po = next((i for i in range(6, -1, -1) if pr[i].get("base") == "L"), None)
    co = next((i for i, c in enumerate(active_row) if c.get("base") == "L"), None)
    pl = next((c["base"] for c in reversed(pr) if is_work_shift(c)), None)
    sem_ant = f"Dom: {pr[6].get('raw') or '—'} | L: {SHORT_DAYS_ES[po] if po is not None else '—'}"
    badge = f"{(6 - po) + co}d→L" if (po is not None and co is not None) else (f"L {SHORT_DAYS_ES[co]}" if co is not None else "Sin L")
    if sum(1 for c in active_row if is_absence_state(c)) >= 5:
        return (sem_ant, f"{badge} · Novedad")
    rot_txt = "Sin cambios"
    if co is not None:
        bl = next((active_row[i]["base"] for i in range(co - 1, -1, -1) if is_work_shift(active_row[i])), pl)
        al = next((active_row[i]["base"] for i in range(co + 1, 7) if is_work_shift(active_row[i])), None)
        rot_txt = f"Rotó tras L ({SHORT_DAYS_ES[co]}): {bl} → {al}" if (bl and al and bl != al) else (f"Rotó inicio: {pl} → {bl}" if (pl and bl and pl != bl) else (f"Mantuvo {bl}" if bl else rot_txt))
    else:
        fc = next((c["base"] for c in active_row if is_work_shift(c)), None)
        rot_txt = f"Rotó inicio: {pl} → {fc}" if (pl and fc and pl != fc) else (f"Mantuvo {fc}" if fc else rot_txt)
    return (sem_ant, f"{badge} · {rot_txt}")


def export_week_to_excel_bytes(week, employees, role_configs=None, rules=None, prev_week=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Horario Semanal"
    start_dt = dt.date.fromisoformat(week["start_date"])
    headers = ["CODIGO", "NOMBRE", "CARGO"] + [f"{DAYS_ES[i]} {(start_dt + dt.timedelta(days=i)).day}-{(start_dt + dt.timedelta(days=i)).month:02d}" for i in range(7)] + ["HORAS ST"]
    ws.append(headers)
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=ci)
        c.font, c.fill, c.alignment, c.border = Font(bold=True, color="0F172A", size=10), PatternFill("solid", fgColor="E2E8F0"), Alignment(horizontal="center", vertical="center"), border
    ws.row_dimensions[1].height = 24

    rc = 2
    for emp in sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"])):
        row_c = week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)])
        ot_h = get_emp_week_ot_hours(week, emp["id"])
        for ci, val in enumerate([emp["codigo"], emp["nombre"], emp["cargo"]] + [c.get("raw", "") for c in row_c] + [ot_h if ot_h > 0 else ""], start=1):
            cell = ws.cell(row=rc, column=ci, value=val)
            cell.border = border
            if ci <= 3:
                cell.alignment, cell.font = Alignment(horizontal="center" if ci == 1 else "left", vertical="center"), Font(size=10, color="0F172A")
            elif ci == len(headers):
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if ot_h > 0:
                    cell.fill, cell.font = PatternFill("solid", fgColor="EDE9FE"), Font(size=10, bold=True, color="5B21B6")
            else:
                bg, fg, _ = get_cell_colors(row_c[ci - 4])
                cell.fill, cell.font, cell.alignment = PatternFill("solid", fgColor=bg.lstrip("#")), Font(size=10, bold=True, color=fg.lstrip("#")), Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[rc].height = 22
        rc += 1

    if role_configs:
        rc += 1
        ws.cell(row=rc, column=1, value="CUADRÍCULA DE COBERTURA Y TAREAS PENDIENTES (ASIGNADOS / META)").font = Font(bold=True, size=10, color="0F172A")
        rc += 1
        for ci, txt in enumerate(["CARGO", "TURNO", "META L-V / S / D"] + SHORT_DAYS_ES + ["HORAS ST"], start=1):
            c = ws.cell(row=rc, column=ci, value=txt)
            c.font, c.fill, c.alignment, c.border = Font(bold=True, size=9, color="0F172A"), PatternFill("solid", fgColor="E2E8F0"), Alignment(horizontal="center", vertical="center"), border
        rc += 1
        for cargo in CARGOS_ORDEN:
            cfg = role_configs.get(cargo)
            if not cfg:
                continue
            for s in get_all_cargo_shifts(cfg):
                tlv, tsa, tdo = get_shift_target_for_day(cfg, s, 0), get_shift_target_for_day(cfg, s, 5), get_shift_target_for_day(cfg, s, 6)
                if tlv == 0 and tsa == 0 and tdo == 0:
                    continue
                ws.cell(row=rc, column=1, value=cargo).border = border
                ws.cell(row=rc, column=2, value=s).border = border
                cm = ws.cell(row=rc, column=3, value=f"{tlv} / {tsa} / {tdo}")
                cm.alignment, cm.border = Alignment(horizontal="center", vertical="center"), border
                ots = 0.0
                for d in range(7):
                    cov = get_shift_coverage_for_day(week, employees, role_configs, cargo, s, d)
                    ots += cov["ot_hours"]
                    td = "—" if cov["target"] == 0 else (f"{cov['assigned']}/{cov['target']} (+{format_hours_str(cov['ot_hours'])}h ST)" if cov["ot_hours"] > 0 else f"{cov['assigned']}/{cov['target']}")
                    dc = ws.cell(row=rc, column=4 + d, value=td)
                    dc.alignment, dc.border = Alignment(horizontal="center", vertical="center"), border
                    if cov["target"] == 0:
                        dc.fill, dc.font = PatternFill("solid", fgColor="F8FAFC"), Font(size=9, color="94A3B8")
                    elif cov["missing"] > 0 and cov["ot_hours"] > 0:
                        dc.fill, dc.font = PatternFill("solid", fgColor="EDE9FE"), Font(bold=True, size=9, color="5B21B6")
                    elif cov["missing"] > 0:
                        dc.fill, dc.font = PatternFill("solid", fgColor="FEE2E2"), Font(bold=True, size=9, color="991B1B")
                    else:
                        dc.fill, dc.font = PatternFill("solid", fgColor="DCFCE7"), Font(bold=True, size=9, color="166534")
                co = ws.cell(row=rc, column=11, value=ots if ots > 0 else "")
                co.alignment, co.border = Alignment(horizontal="center", vertical="center"), border
                rc += 1

    for idx, w in enumerate([12, 24, 26] + [20] * 7 + [12], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    if role_configs:
        ws2 = wb.create_sheet("Cobertura AT, ST y Alertas")
        tech_cov, tech_cfg = get_daily_tech_coverage(week, employees, role_configs), role_configs.get("Técnico de Operaciones", {})
        ws2.append(["COBERTURA TÉCNICO DE OPERACIONES Y APOYO AT"])
        ws2.cell(row=1, column=1).font = Font(bold=True, size=11, color="0F172A")
        h2 = ["Turno", "Regla AT"] + [f"{SHORT_DAYS_ES[i]} {(start_dt + dt.timedelta(days=i)).day}-{(start_dt + dt.timedelta(days=i)).month:02d}" for i in range(7)]
        ws2.append(h2)
        for ci in range(1, len(h2) + 1):
            c = ws2.cell(row=2, column=ci)
            c.font, c.fill, c.border, c.alignment = Font(bold=True, size=10, color="0F172A"), PatternFill("solid", fgColor="E2E8F0"), border, Alignment(horizontal="center", vertical="center")
        r2 = 3
        for s in get_all_cargo_shifts(tech_cfg):
            ws2.cell(row=r2, column=1, value=s).border = border
            ws2.cell(row=r2, column=2, value="Solo Técnico directo" if is_tech_no_at(s) else "Acepta apoyo AT").border = border
            for d in range(7):
                t = get_shift_target_for_day(tech_cfg, s, d)
                mc = next((x for x in tech_cov if x["day_idx"] == d and x["shift_code"] == s), None)
                codes = ", ".join([m["codigo"] for m in (mc["direct_members"] if mc else [])] + [f"{m['codigo']}AT" for m in (mc["at_members"] if mc else [])]) or "—"
                ta = mc["total_assigned"] if mc else 0
                c = ws2.cell(row=r2, column=3 + d, value=f"{ta}/{t} [{codes}]")
                c.border, c.alignment = border, Alignment(horizontal="center", vertical="center")
                c.fill, c.font = (PatternFill("solid", fgColor="FEE2E2"), Font(bold=True, size=9, color="991B1B")) if ta < t else (PatternFill("solid", fgColor="DCFCE7"), Font(size=9, color="166534"))
            r2 += 1

        r2 += 1
        ws2.cell(row=r2, column=1, value="POSICIONES Y HORAS EN SOBRETIEMPO (ST)").font = Font(bold=True, size=11, color="0F172A")
        r2 += 1
        ot_plans = week.get("overtime_plans", [])
        if not ot_plans:
            ws2.cell(row=r2, column=1, value="Sin sobretiempo registrado.")
            r2 += 1
        else:
            for ci, oh in enumerate(["Día", "Cargo", "Turno", "Horas ST", "Modalidad", "Colaborador"], start=1):
                c = ws2.cell(row=r2, column=ci, value=oh)
                c.font, c.fill, c.border = Font(bold=True, size=9, color="0F172A"), PatternFill("solid", fgColor="EDE9FE"), border
            r2 += 1
            emp_map = {e["id"]: e for e in employees}
            for ot in ot_plans:
                eo = emp_map.get(ot.get("emp_id"))
                for ci, vo in enumerate([DAYS_ES[int(ot["day_idx"])], ot["cargo"], ot["shift_code"], float(ot["hours"]), ot.get("mode", ""), f"{eo['codigo']} {eo['nombre']}" if eo else "Posición marcada"], start=1):
                    ws2.cell(row=r2, column=ci, value=vo).border = border
                r2 += 1
        if rules:
            r2 += 1
            ws2.cell(row=r2, column=1, value="ALERTAS ACTIVAS").font = Font(bold=True, size=11, color="0F172A")
            r2 += 1
            for iss in (validate_schedule(week, employees, role_configs, rules, prev_week) or [{"type": "OK", "msg": "Sin alertas."}]):
                ws2.cell(row=r2, column=1, value=iss["type"]).font = Font(bold=True, size=9)
                ws2.cell(row=r2, column=2, value=iss["msg"])
                r2 += 1
        for idx, w in enumerate([18, 26, 22, 18, 24, 28, 22, 22, 22], start=1):
            ws2.column_dimensions[get_column_letter(idx)].width = w

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


def export_empty_template_bytes():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plantilla"
    ws.append(["CODIGO", "NOMBRE", "CARGO"] + DAYS_ES)
    ws.append(["12896", "Alexis Mojica", "Analista de Operaciones", "03:00-11:00", "03:00-11:00 AT", "03:00-11:00", "03:00-11:00", "03:00-11:00", "03:00-11:00", "L"])
    for idx, w in enumerate([12, 24, 26] + [18] * 7, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()


def export_workspace_json_bytes():
    return json.dumps({"version": 3, "exported_at": dt.datetime.now().isoformat(), "employees": st.session_state["employees"], "weeks": st.session_state["weeks"], "active_week_idx": st.session_state["active_week_idx"], "role_configs": st.session_state["role_configs"], "rules": st.session_state["rules"], "scheduled_novedades": st.session_state["scheduled_novedades"]}, ensure_ascii=False, indent=2).encode("utf-8")


def import_workspace_json_bytes(raw_bytes):
    data = json.loads(raw_bytes.decode("utf-8"))
    if "employees" not in data or "weeks" not in data:
        raise ValueError("El JSON no corresponde a un respaldo válido del planificador.")
    push_undo("Restaurar respaldo JSON")
    st.session_state["employees"] = data["employees"]
    for w in data["weeks"]:
        w.setdefault("overtime_plans", [])
    st.session_state["weeks"] = data["weeks"]
    st.session_state["active_week_idx"] = min(int(data.get("active_week_idx", 0)), max(0, len(data["weeks"]) - 1))
    if "role_configs" in data:
        for cn, dc in DEFAULT_ROLE_CONFIGS.items():
            cfg = data["role_configs"].setdefault(cn, copy.deepcopy(dc))
            cfg.setdefault("overtime_enabled", dc.get("overtime_enabled", True))
            cfg.setdefault("overtime_default_hours", dc.get("overtime_default_hours", 4.0))
        st.session_state["role_configs"] = data["role_configs"]
    if "rules" in data:
        mr = copy.deepcopy(DEFAULT_RULES)
        mr.update(data["rules"])
        st.session_state["rules"] = mr
    st.session_state["scheduled_novedades"] = data.get("scheduled_novedades", [])
    st.session_state["preview_draft_week"] = None
    st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"] = False


def parse_dataframe_to_roster(df, start_iso):
    cols = {strip_accents(str(c)).upper().strip(): c for c in df.columns}
    col_cod = next((v for k, v in cols.items() if "COD" in k), None)
    col_nom = next((v for k, v in cols.items() if "NOMB" in k), None)
    col_car = next((v for k, v in cols.items() if "CARGO" in k or "PUESTO" in k), None)
    day_cols = [next((v for k, v in cols.items() if strip_accents(d) in k or strip_accents(d)[:3] in k), df.columns[3 + i] if len(df.columns) >= 10 else None) for i, d in enumerate(DAYS_ES)]
    if not col_nom or len([c for c in day_cols if c is not None]) < 7:
        raise ValueError("El archivo o texto debe incluir columnas CODIGO, NOMBRE, CARGO y los 7 días (LUNES a DOMINGO).")
    new_emps, assigns = [], {}
    for idx, row in df.iterrows():
        nom = str(row.get(col_nom, "") or "").strip()
        if not nom or nom.lower() == "nan":
            continue
        cod = str(row.get(col_cod, "") or "").strip() if col_cod else str(idx + 1)
        cod = cod[:-2] if cod.endswith(".0") else cod
        c_raw = str(row.get(col_car, "") or "Auxiliar de Operaciones").strip() if col_car else "Auxiliar de Operaciones"
        cargo = next((c for c in CARGOS_ORDEN if strip_accents(c).lower() == strip_accents(c_raw).lower()), "Auxiliar de Operaciones")
        cells = [parse_raw_cell("" if pd.isna(row.get(dc)) else str(row.get(dc))) for dc in day_cols]
        eid = cod or f"emp_{idx}"
        new_emps.append({"id": eid, "codigo": cod, "nombre": nom, "cargo": cargo, "puede_at": any(c.get("is_at") for c in cells) or cargo in ("Analista de Operaciones", "Auxiliar de Operaciones"), "activo": True})
        assigns[eid] = cells
    if not new_emps:
        raise ValueError("No se encontraron filas válidas de colaboradores.")
    return new_emps, {"id": f"week_{start_iso}", "start_date": start_iso, "label": week_label_from_monday(start_iso), "assignments": assigns, "overtime_plans": []}


def parse_pasted_text_to_roster(text, start_iso):
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if len(lines) < 2:
        raise ValueError("Pega la fila de encabezados (CODIGO, NOMBRE, CARGO, LUNES...DOMINGO) y al menos un colaborador.")
    sep = "\t" if "\t" in lines[0] else (";" if lines[0].count(";") >= 5 else ",")
    rows = [[c.strip() for c in ln.split(sep)] for ln in lines]
    mx = max(len(r) for r in rows)
    return parse_dataframe_to_roster(pd.DataFrame([r + [""] * (mx - len(r)) for r in rows[1:]], columns=rows[0] + [""] * (mx - len(rows[0]))), start_iso)


def commit_imported_roster(new_emps, new_week, merge_history=True):
    push_undo("Importar programación")
    if not merge_history or not st.session_state["weeks"]:
        st.session_state["employees"], st.session_state["weeks"], st.session_state["active_week_idx"] = new_emps, [new_week], 0
    else:
        ex_map = {e["id"]: e for e in st.session_state["employees"]}
        for ne in new_emps:
            eid = ne["id"]
            if eid in ex_map:
                ex_map[eid]["nombre"], ex_map[eid]["cargo"] = ne["nombre"], ne["cargo"]
                if any(c.get("is_at") for c in new_week["assignments"].get(eid, [])):
                    ex_map[eid]["puede_at"] = True
            else:
                st.session_state["employees"].append(ne)
                for w in st.session_state["weeks"]:
                    w["assignments"].setdefault(eid, [parse_raw_cell("") for _ in range(7)])
        for e in st.session_state["employees"]:
            new_week["assignments"].setdefault(e["id"], [parse_raw_cell("") for _ in range(7)])
        ew_idx = next((i for i, w in enumerate(st.session_state["weeks"]) if w["start_date"] == new_week["start_date"]), None)
        if ew_idx is not None:
            st.session_state["weeks"][ew_idx], st.session_state["active_week_idx"] = new_week, ew_idx
        else:
            st.session_state["weeks"].append(new_week)
            st.session_state["weeks"].sort(key=lambda w: w["start_date"])
            st.session_state["active_week_idx"] = next(i for i, w in enumerate(st.session_state["weeks"]) if w["start_date"] == new_week["start_date"])
    st.session_state["rerotate_offset"] = st.session_state["preview_seed_offset"] = 0
    st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"] = False


def render_uncovered_tasks_grid(key_prefix, week, employees, role_configs):
    start_dt = dt.date.fromisoformat(week["start_date"])
    uncovered = compute_uncovered_tasks(week, employees, role_configs)
    st.subheader("Cuadrícula Semanal de Tareas Pendientes y Cobertura por Día")
    gc1, gc2, gc3, gc4 = st.columns([2.0, 2.0, 1.2, 1.2])
    cargo_f = gc1.selectbox("Filtrar cuadrícula por cargo", ["TODOS"] + CARGOS_ORDEN, key=f"{key_prefix}_cargo")
    only_missing = gc2.checkbox("Mostrar solo posiciones con faltantes o ST", value=True, key=f"{key_prefix}_only_miss")
    gc3.metric("Vacantes totales", sum(u["missing"] for u in uncovered))
    gc4.metric("Horas ST semana", f"{format_hours_str(get_week_total_ot_hours(week))}h")

    grid_rows = []
    for cargo in CARGOS_ORDEN:
        if cargo_f != "TODOS" and cargo != cargo_f:
            continue
        cfg = role_configs.get(cargo, {})
        for s in get_all_cargo_shifts(cfg):
            dcs = [get_shift_coverage_for_day(week, employees, role_configs, cargo, s, d) for d in range(7)]
            if any(dc["target"] > 0 for dc in dcs) and (not only_missing or any(dc["missing"] > 0 or dc["ot_hours"] > 0 for dc in dcs)):
                grid_rows.append((cargo, s, cfg, bool(cfg.get("overtime_enabled", True)), dcs))
    if not grid_rows:
        st.success("¡100% cubierto! No hay tareas pendientes en los filtros seleccionados.")
        return

    day_hdrs = []
    for d in range(7):
        d_obj = start_dt + dt.timedelta(days=d)
        dm = sum(u["missing"] for u in uncovered if u["day_idx"] == d and (cargo_f == "TODOS" or u["cargo"] == cargo_f))
        dot = round(sum(float(p.get("hours", 0.0)) for p in week.get("overtime_plans", []) if int(p.get("day_idx", -1)) == d and (cargo_f == "TODOS" or p.get("cargo") == cargo_f)), 2)
        bits = [f"<span style='color:#B91C1C;'>{dm} pend.</span>" if dm > 0 else "<span style='color:#15803D;'>OK</span>"]
        if dot > 0:
            bits.append(f"<span style='color:#6D28D9;'>{format_hours_str(dot)}h ST</span>")
        day_hdrs.append(f"<div>{SHORT_DAYS_ES[d]} {d_obj.day}-{MONTHS_ES[d_obj.month - 1]}</div><div style='font-size:10px;font-weight:700;'>{' · '.join(bits)}</div>")

    th_html = "<th class='pt-th'>CARGO</th><th class='pt-th'>TURNO</th><th class='pt-th'>META (L-V / S / D)</th>" + "".join(f"<th class='pt-thd'>{dh}</th>" for dh in day_hdrs)
    emp_map = {e["id"]: e for e in employees}
    body = []
    for cargo, s, cfg, ot_en, dcs in grid_rows:
        sb, sf, sbrd = get_cell_colors(parse_raw_cell(s))
        no_at = " <span style='font-size:10px;color:#B91C1C;font-weight:700;'>(Sin AT)</span>" if (cargo == "Técnico de Operaciones" and is_tech_no_at(s)) else ""
        st_b = " <span class='pt-b' style='background:#EDE9FE;color:#5B21B6;border:1px solid #C4B5FD;'>ST ON</span>" if ot_en else ""
        rc = (
            f"<td class='pt-td' style='font-weight:600;color:#0F172A;'>{esc(cargo)}{st_b}</td>"
            f"<td class='pt-td'><span style='display:inline-block;padding:2px 8px;border-radius:4px;background:{sb};color:{sf};border:1px solid {sbrd};font-weight:800;'>{esc(s)}</span>{no_at}</td>"
            f"<td class='pt-td' style='text-align:center;color:#475569;font-weight:600;'>{get_shift_target_for_day(cfg, s, 0)} / {get_shift_target_for_day(cfg, s, 5)} / {get_shift_target_for_day(cfg, s, 6)}</td>"
        )
        for dc in dcs:
            if dc["target"] == 0:
                rc += "<td class='pt-td' style='background:#F8FAFC;color:#94A3B8;text-align:center;'>—</td>"
                continue
            oth = dc["ot_hours"]
            ote = [emp_map[p["emp_id"]]["codigo"] for p in dc["ot_entries"] if p.get("emp_id") in emp_map]
            who = f" ({', '.join(ote)})" if ote else " (Posición ST)"
            if dc["missing"] == 0 and oth > 0:
                bg, fg, brd, l1, l2 = "#CCFBF1", "#115E59", "1px solid #5EEAD4", f"✓ {dc['assigned']}/{dc['target']}", f"ST {format_hours_str(oth)}h{who}"
            elif dc["missing"] == 0:
                bg, fg, brd, l1, l2 = "#DCFCE7", "#166534", "1px solid #86EFAC", f"✓ {dc['assigned']}/{dc['target']}", ""
            elif oth > 0:
                bg, fg, brd, l1, l2 = "#EDE9FE", "#5B21B6", "2px solid #7C3AED", f"Falta {dc['missing']} ({dc['assigned']}/{dc['target']})", f"⏱ ST {format_hours_str(oth)}h{who}"
            else:
                bg, fg, brd, l1, l2 = "#FEE2E2", "#991B1B", "2px solid #EF4444", f"Falta {dc['missing']} ({dc['assigned']}/{dc['target']})", "Sin cubrir"
            rc += f"<td class='pt-gcell' style='border:{brd};background:{bg};color:{fg};'><div style='font-size:13px;font-weight:800;'>{esc(l1)}</div>{f'<div style=\"font-size:11px;font-weight:700;margin-top:2px;\">{esc(l2)}</div>' if l2 else ''}</td>"
        body.append(f"<tr>{rc}</tr>")
    st.markdown(f"{TABLE_CSS}<div class='pt-wrap'><table class='pt-tbl'><thead><tr>{th_html}</tr></thead><tbody>{''.join(body)}</tbody></table></div>", unsafe_allow_html=True)


def render_overtime_manager(key_prefix, week, week_idx, employees, role_configs):
    with st.expander("⏱️ Gestión de Sobretiempo (ST) — Habilitar posiciones y asignar horas personalizadas", expanded=False):
        st.caption("Elige qué posiciones quieres poner en sobretiempo, define la cantidad de horas exactas que desees y asígnalas a un colaborador o déjalas marcadas en la cuadrícula.")
        st.markdown("**1. Posiciones habilitadas para trabajar en Sobretiempo (ST)**")
        ot_cols = st.columns(4)
        for ic, cargo in enumerate(CARGOS_ORDEN):
            role_configs[cargo]["overtime_enabled"] = ot_cols[ic % 4].checkbox(cargo, value=bool(role_configs[cargo].get("overtime_enabled", True)), key=f"{key_prefix}_en_{cargo}")
        enabled_cargos = [c for c in CARGOS_ORDEN if role_configs[c].get("overtime_enabled", True)]
        if not enabled_cargos:
            st.info("Activa al menos una posición arriba para configurar sobretiempo.")
            return

        st.divider()
        st.markdown("**2. Colocar posición en Sobretiempo y cantidad de horas**")
        uncovered = compute_uncovered_tasks(week, employees, role_configs)
        c1, c2 = st.columns([1.8, 2.2])
        src_mode = c1.radio("Origen de posición", ["Elegir desde tareas faltantes", "Elegir cualquier cargo y turno habilitado"], index=0 if uncovered else 1, horizontal=True, key=f"{key_prefix}_src")
        incl_all = c2.checkbox("Incluir cargos aunque no tengan ST marcado arriba", value=False, key=f"{key_prefix}_all")
        avail_cargos = CARGOS_ORDEN if incl_all else enabled_cargos
        unc_f = [u for u in uncovered if u["cargo"] in avail_cargos]

        if src_mode == "Elegir desde tareas faltantes" and unc_f:
            lbls = [f"{u['day_name']} · {u['cargo']} · {u['shift_code']} (Faltan {u['missing']})" for u in unc_f]
            cu = unc_f[lbls.index(st.selectbox("Posición pendiente a cubrir con ST", lbls, key=f"{key_prefix}_slot"))]
            sd_idx, s_cargo, s_shift = cu["day_idx"], cu["cargo"], cu["shift_code"]
        else:
            if src_mode == "Elegir desde tareas faltantes" and not unc_f:
                st.info("No hay tareas faltantes en los cargos habilitados; selecciona manualmente el día, cargo y turno.")
            s1, s2, s3 = st.columns([1.1, 1.6, 1.3])
            sd_idx = DAYS_ES.index(s1.selectbox("Día", DAYS_ES, key=f"{key_prefix}_d_man"))
            s_cargo = s2.selectbox("Posición / Cargo", avail_cargos, key=f"{key_prefix}_c_man")
            s_shift = s3.selectbox("Turno", get_all_cargo_shifts(role_configs[s_cargo]) or ["08:00-17:00"], key=f"{key_prefix}_s_man")

        o1, o2, o3, o4 = st.columns([1.1, 1.6, 2.1, 0.9])
        ot_h = float(o1.number_input("Horas de ST", 0.5, 24.0, value=float(role_configs.get(s_cargo, {}).get("overtime_default_hours", 4.0)), step=0.5, key=f"{key_prefix}_hrs_{s_cargo}"))
        ot_mode = o2.selectbox("Modalidad", ["Solo marcar posición en ST", "Día Libre / Turno extra", "Extender turno después", "Extender turno antes"], key=f"{key_prefix}_mode")
        active_e = sorted([e for e in employees if e["activo"]], key=lambda e: (0 if e["cargo"] == s_cargo else 1, CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
        e_opts = ["(Sin asignar — solo marcar posición en ST)"] + [f"{e['codigo']} — {e['nombre']} ({e['cargo']} · Hoy: {week['assignments'].get(e['id'], [parse_raw_cell('')] * 7)[sd_idx].get('raw') or 'Libre'})" for e in active_e]
        e_objs = [None] + active_e
        sel_e = o3.selectbox("Colaborador", e_opts, index=0 if ot_mode == "Solo marcar posición en ST" else (1 if len(e_opts) > 1 else 0), disabled=(ot_mode == "Solo marcar posición en ST"), key=f"{key_prefix}_emp")
        ot_at = o4.checkbox("Con AT", value=(s_cargo == "Técnico de Operaciones" and not is_tech_no_at(s_shift)), key=f"{key_prefix}_at")

        if st.button("➕ Aplicar Sobretiempo (ST)", type="primary", key=f"{key_prefix}_apply"):
            try:
                ce = None if ot_mode == "Solo marcar posición en ST" else e_objs[e_opts.index(sel_e)]
                if ot_mode != "Solo marcar posición en ST" and ce is None:
                    raise ValueError("Selecciona un colaborador o cambia la modalidad a 'Solo marcar posición en ST'.")
                push_undo("Agregar sobretiempo ST")
                role_configs[s_cargo]["overtime_default_hours"] = ot_h
                st.session_state["weeks"][week_idx] = apply_overtime_plan_to_week(week, sd_idx, s_cargo, s_shift, ot_h, emp_id=(ce["id"] if ce else ""), mode=ot_mode, is_at=ot_at)
                st.success(f"Sobretiempo de {format_hours_str(ot_h)}h aplicado a {DAYS_ES[sd_idx]} · {s_cargo} ({s_shift}).")
                st.rerun()
            except Exception as exc:
                st.error(str(exc))

        ot_plans = week.get("overtime_plans", [])
        if ot_plans:
            st.divider()
            st.markdown(f"**3. Sobretiempos registrados ({len(ot_plans)} · Total {format_hours_str(get_week_total_ot_hours(week))}h)**")
            emp_map = {e["id"]: e for e in employees}
            for ot in ot_plans:
                eo = emp_map.get(ot.get("emp_id"))
                who = f"{eo['codigo']} {eo['nombre']}" if eo else "Posición marcada (sin colaborador)"
                oc1, oc2 = st.columns([5.2, 1.0])
                oc1.markdown(f"<div style='padding:6px 10px;border-radius:6px;background:#EDE9FE;color:#4C1D95;border:1px solid #C4B5FD;font-size:12px;'><strong>{esc(DAYS_ES[int(ot['day_idx'])])}</strong> · <strong>{esc(ot['cargo'])}</strong> ({esc(ot['shift_code'])}) · <strong>+{format_hours_str(ot['hours'])}h ST</strong> · {esc(ot.get('mode', ''))} · {esc(who)}</div>", unsafe_allow_html=True)
                if oc2.button("Quitar", key=f"{key_prefix}_del_{ot['id']}", use_container_width=True):
                    push_undo("Quitar sobretiempo ST")
                    st.session_state["weeks"][week_idx] = remove_overtime_plan_from_week(week, ot["id"])
                    st.rerun()


def render_novedad_form(key_prefix, employees, default_start_str, allow_rerotate=True, active_week_exists=True):
    emps = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
    if not emps:
        st.info("No hay colaboradores activos.")
        return
    lbls = [f"{e['codigo']} — {e['nombre']} ({e['cargo']})" for e in emps]
    dm = dt.date.fromisoformat(default_start_str)
    k1, k2 = f"{key_prefix}_d1", f"{key_prefix}_d2"
    st.session_state.setdefault(k1, dm)
    st.session_state.setdefault(k2, dm + dt.timedelta(days=4))
    p1, p2, p3, p4 = st.columns(4)
    for btn, lbl, d1o, d2o, sk in ((p1, "Solo 1 día", 0, 0, "p1"), (p2, "Lun–Vie (5 días)", 0, 4, "p2"), (p3, "Sáb–Dom", 5, 6, "p3"), (p4, "Toda la semana", 0, 6, "p4")):
        if btn.button(lbl, key=f"{key_prefix}_{sk}", use_container_width=True):
            st.session_state[k1], st.session_state[k2] = dm + dt.timedelta(days=d1o), dm + dt.timedelta(days=d2o)
            st.rerun()
    c1, c2, c3, c4 = st.columns([2.2, 1.2, 1.1, 1.1])
    se = c1.selectbox("Colaborador", lbls, key=f"{key_prefix}_emp")
    st_t = c2.selectbox("Tipo de novedad", NOVEDAD_OPTIONS, key=f"{key_prefix}_tipo")
    ds, de = c3.date_input("Desde", key=k1), c4.date_input("Hasta", key=k2)
    o1, o2, o3 = st.columns(3)
    sv = o1.checkbox("Guardar para futuras semanas", value=True, key=f"{key_prefix}_save")
    ap = o2.checkbox("Aplicar en semanas ya creadas", value=active_week_exists, disabled=not active_week_exists, key=f"{key_prefix}_apply")
    rr = o3.checkbox("Re-rotar semana activa", value=False, disabled=not active_week_exists, key=f"{key_prefix}_rerot") if allow_rerotate else False
    if st.button("Guardar Novedad", type="primary", key=f"{key_prefix}_submit"):
        push_undo(f"Novedad {st_t}")
        emp = emps[lbls.index(se)]
        nov = {"id": f"nov_{emp['id']}_{dt.datetime.now().timestamp()}", "emp_id": emp["id"], "tipo": st_t, "start_date": min(ds, de).strftime("%Y-%m-%d"), "end_date": max(ds, de).strftime("%Y-%m-%d")}
        if sv:
            st.session_state["scheduled_novedades"].append(nov)
        tot = 0
        if ap and st.session_state["weeks"]:
            nws = []
            for w in st.session_state["weeks"]:
                nw, cnt = apply_novedad_to_week(w, nov)
                tot += cnt
                nws.append(nw)
            st.session_state["weeks"] = nws
        if rr and st.session_state["weeks"]:
            trigger_rerotate_active_week(st.session_state["employees"], st.session_state["role_configs"], st.session_state["rules"])
        st.success(f"Novedad {st_t} registrada para {emp['nombre']}. Días aplicados: {tot}.")
        st.rerun()


def render_no_active_week_reminder(section_title):
    st.markdown(f"<div style='background:#FFF;border:1px solid #CBD5E1;border-left:5px solid #0369A1;border-radius:10px;padding:20px 24px;margin:10px 0;max-width:860px;'><h3 style='margin:0 0 8px 0;color:#0F172A;'>No hay ninguna semana activa cargada</h3><p style='margin:0;color:#475569;font-size:14px;'>Para usar <strong>{esc(section_title)}</strong>, abre la pestaña <strong>Importar / Exportar Excel</strong> y carga tu programación base o un respaldo <code>.json</code>.</p></div>", unsafe_allow_html=True)


def render_inline_week_cell_editor(key_prefix, target_week, employees, role_configs, is_preview_draft=False):
    emps = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
    if not emps:
        st.info("No hay colaboradores activos.")
        return
    lbls = [f"{e['codigo']} — {e['nombre']} ({e['cargo']})" for e in emps]
    ed1, ed2, ed3 = st.columns([2.2, 1.1, 1.1])
    se = ed1.selectbox("Colaborador", lbls, key=f"{key_prefix}_emp")
    d1_i, d2_i = DAYS_ES.index(ed2.selectbox("Desde día", DAYS_ES, index=0, key=f"{key_prefix}_d1")), DAYS_ES.index(ed3.selectbox("Hasta día", DAYS_ES, index=0, key=f"{key_prefix}_d2"))
    d2_i = max(d1_i, d2_i)
    emp_obj = emps[lbls.index(se)]
    cc = target_week["assignments"].get(emp_obj["id"], [parse_raw_cell("") for _ in range(7)])[d1_i]
    opts = ["(Escribir manual)"] + role_configs.get(emp_obj["cargo"], {}).get("rotation_pool", []) + list(SPECIAL_STATES)
    ed4, ed5, ed6, ed7, ed8, ed9 = st.columns([1.6, 1.6, 0.65, 0.7, 0.85, 0.9])
    sp = ed4.selectbox("Turno o novedad rápida", opts, key=f"{key_prefix}_preset")
    mv = ed5.text_input("Valor de celda", value=(cc.get("raw", "") if sp == "(Escribir manual)" else sp), key=f"{key_prefix}_val_{emp_obj['id']}_{d1_i}_{sp}")
    c_at, c_cap = ed6.checkbox("AT", value=cc.get("is_at", False), key=f"{key_prefix}_at"), ed7.checkbox("CAP", value=cc.get("is_cap", False), key=f"{key_prefix}_cap")
    ot_h = float(ed8.number_input("H. ST", 0.0, 24.0, value=float(cc.get("ot_hours", 0.0)), step=0.5, key=f"{key_prefix}_ot_{emp_obj['id']}_{d1_i}"))
    c_lk = ed9.checkbox("Fijar", value=cc.get("locked", False), key=f"{key_prefix}_lock")
    sv_nov = st.checkbox("Guardar también en Novedades programadas si es novedad", value=True, key=f"{key_prefix}_save_nov")

    if st.button("Guardar cambio en rango seleccionado", type="primary", key=f"{key_prefix}_save_btn"):
        if not is_preview_draft:
            push_undo(f"Editar {emp_obj['nombre']}")
        bc = mv.strip()
        if bc.upper() in SPECIAL_STATES:
            fr, fl = bc.upper(), True
        else:
            pm = parse_raw_cell(bc)
            fr, fl = format_cell_raw(pm["base"], c_at, c_cap or pm["is_cap"], ot_h if ot_h > 0 else pm.get("ot_hours", 0.0)), c_lk
        row = target_week["assignments"].setdefault(emp_obj["id"], [parse_raw_cell("") for _ in range(7)])
        for dd in range(d1_i, d2_i + 1):
            row[dd] = parse_raw_cell(fr, locked=fl)
        if is_preview_draft:
            st.session_state["preview_dirty"] = True
        if sv_nov and bc.upper() in SPECIAL_STATES:
            st.session_state["scheduled_novedades"].append({"id": f"nov_{emp_obj['id']}_{dt.datetime.now().timestamp()}", "emp_id": emp_obj["id"], "tipo": bc.upper(), "start_date": add_days_iso(target_week["start_date"], d1_i), "end_date": add_days_iso(target_week["start_date"], d2_i)})
        st.success(f"Actualizado {emp_obj['nombre']} de {DAYS_ES[d1_i]} a {DAYS_ES[d2_i]}.")
        st.rerun()


# ----------------- INICIO DE APP -----------------
init_state()
sync_widget_state_to_configs()

st.title("Planificador de Turnos Operativos")
st.caption("Rotación semanal · Descansos 12h / 24h · Cuadrícula de Tareas Pendientes · Sobretiempo (ST) personalizable · Cobertura AT / CAP")

weeks, employees, role_configs, rules = st.session_state["weeks"], st.session_state["employees"], st.session_state["role_configs"], st.session_state["rules"]
has_weeks = len(weeks) > 0
if has_weeks:
    st.session_state["active_week_idx"] = min(st.session_state["active_week_idx"], len(weeks) - 1)
    active_idx = st.session_state["active_week_idx"]
    active_week = weeks[active_idx]
    active_week.setdefault("overtime_plans", [])
    prev_week = weeks[active_idx - 1] if active_idx > 0 else None
else:
    active_idx, active_week, prev_week = 0, None, None

top1, top2, top3, top4, top5 = st.columns([2.8, 1.0, 1.0, 1.8, 1.6])
with top1:
    if has_weeks:
        wl = [f"{i + 1}. {w['label']}" for i, w in enumerate(weeks)]
        ci = wl.index(st.selectbox("Semana activa", wl, index=active_idx))
        if ci != active_idx:
            st.session_state["active_week_idx"] = ci
            st.rerun()
    else:
        st.selectbox("Semana activa", ["— Sin semana activa cargada —"], index=0, disabled=True)

with top2:
    st.write("")
    st.write("")
    us = st.session_state["undo_stack"]
    if st.button("↩ Deshacer", disabled=not us, help=(f"Deshacer: {us[-1]['label']}" if us else "Sin acciones"), use_container_width=True):
        undone = pop_undo()
        if undone:
            st.toast(f"Deshecho: {undone}")
        st.rerun()

with top3:
    st.write("")
    st.write("")
    if st.button("Eliminar", disabled=not has_weeks, use_container_width=True):
        push_undo("Eliminar semana")
        st.session_state["weeks"].pop(active_idx)
        st.session_state["active_week_idx"] = max(0, active_idx - 1)
        st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
        st.session_state["preview_dirty"] = False
        st.rerun()

with top4:
    st.write("")
    st.write("")
    if st.button("Generar Siguiente Semana", type="primary", disabled=not has_weeks, use_container_width=True):
        push_undo("Generar siguiente semana")
        nw, at_c = generate_next_week(weeks[-1], employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], history_weeks=weeks)
        st.session_state["weeks"].append(nw)
        st.session_state["active_week_idx"] = len(st.session_state["weeks"]) - 1
        st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
        st.session_state["preview_seed_offset"] = 0
        st.session_state["preview_dirty"] = False
        st.success(f"Semana '{nw['label']}' generada ({at_c} turno(s) AT).")
        st.rerun()

with top5:
    st.write("")
    st.write("")
    if has_weeks:
        st.download_button("Descargar Excel (.xlsx)", data=export_week_to_excel_bytes(active_week, employees, role_configs, rules, prev_week), file_name=f"Horario_{active_week['start_date']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    else:
        st.button("Descargar Excel (.xlsx)", disabled=True, use_container_width=True)

if has_weeks:
    issues = validate_schedule(active_week, employees, role_configs, rules, prev_week)
    uncovered = compute_uncovered_tasks(active_week, employees, role_configs)
    rule_issues = [i for i in issues if i["type"] in ("REST_DAY_OFF", "REST_12H", "WORK_STREAK")]
    m1, m2, m3, m4, m5, m6, m7 = st.columns(7)
    m1.metric("Activos", sum(1 for e in employees if e["activo"]))
    m2.metric("Novedades", sum(1 for e in employees if e["activo"] and any(is_absence_state(c) for c in active_week["assignments"].get(e["id"], []))))
    m3.metric("Turnos AT", sum(sum(1 for c in active_week["assignments"].get(e["id"], []) if c.get("is_at")) for e in employees if e["activo"]))
    m4.metric("Horas ST", f"{format_hours_str(get_week_total_ot_hours(active_week))}h")
    m5.metric("Descansos / Rachas", "OK" if not rule_issues else f"{len(rule_issues)} alerta(s)")
    tg = sum(1 for i in issues if i["type"] == "UNCOVERED_TECH")
    m6.metric("Técnicos", "100% cubierto" if tg == 0 else f"{tg} faltante(s)")
    m7.metric("Tareas sin cubrir", sum(u["missing"] for u in uncovered))
else:
    issues, rule_issues, uncovered = [], [], []
    st.info("Sin semana activa: abre **Importar / Exportar Excel** para cargar tu programación o un respaldo `.json`.")

tab1, tab2, tab3, tab4, tab5 = st.tabs(["Horario Semanal", "Rotación y Descansos", "Cobertura y Apoyo AT", "Turnos, Reglas y Personal", "Importar / Exportar Excel"])

with tab1:
    if not has_weeks:
        render_no_active_week_reminder("Horario Semanal")
    else:
        f1, f2, f3, f4, f5, f6 = st.columns([1.8, 1.4, 1.0, 1.0, 1.2, 1.4])
        sq = f1.text_input("Buscar código o nombre", placeholder="Ej. 671 o Guardao")
        csel = f2.selectbox("Filtrar por cargo", ["TODOS"] + CARGOS_ORDEN, key="t1_cargo")
        only_al = f3.checkbox(f"Solo alertas ({len(rule_issues)})", key="t1_alerts")
        only_cs = f4.checkbox("Solo CAP / ST", key="t1_cap_st")
        show_pr = f5.checkbox("Ver ref. sem. ant.", value=True, key="t1_prev")
        if f6.button("Auto-cubrir Técnicos (AT)", use_container_width=True):
            push_undo("Auto-cubrir Técnicos AT")
            nw, cnt = auto_assign_at(active_week, employees, role_configs, rules, prev_week, compute_employee_equity(weeks[:active_idx], employees))
            st.session_state["weeks"][active_idx] = nw
            st.success(f"Se asignaron {cnt} turno(s) AT.")
            st.rerun()

        leg = [("#70AD47", "#558733", "Mañana (03:00)"), ("#B6C3B4", "#92A390", "Mañana (06:00)"), ("#CC9900", "#9E7600", "Tarde (11:00)"), ("#C850B0", "#9E3889", "Apoyo AT / 13:00"), ("#8E9FB4", "#6C7F96", "Noche (19:00)"), ("#25A9D8", "#1885AD", "Líder / 20:00"), ("#B6BE5F", "#8E9640", "Trasnoche (23:00)"), ("#C6B39A", "#A89378", "L (Libre)"), ("#EDE9FE", "#7C3AED", "Sobretiempo (ST)")]
        st.markdown("<div style='margin:4px 0 8px 0;display:flex;flex-wrap:wrap;gap:12px;'>" + "".join(f"<span style='display:inline-flex;align-items:center;gap:5px;font-size:11px;color:#475569;'><span style='width:13px;height:13px;border-radius:3px;background:{bg};border:1px solid {bd};display:inline-block;'></span>{esc(lb)}</span>" for bg, bd, lb in leg) + "</div>", unsafe_allow_html=True)

        sdt = dt.date.fromisoformat(active_week["start_date"])
        d_hdrs = []
        for i in range(7):
            do = sdt + dt.timedelta(days=i)
            atd = sum(1 for e in employees if e["activo"] and active_week["assignments"].get(e["id"], [{}] * 7)[i].get("is_at"))
            cpd = sum(1 for e in employees if e["activo"] and active_week["assignments"].get(e["id"], [{}] * 7)[i].get("is_cap"))
            std = round(sum(float(p.get("hours", 0.0)) for p in active_week.get("overtime_plans", []) if int(p.get("day_idx", -1)) == i), 2)
            sb = ([f"<span style='color:#9E3889;'>{atd} AT</span>"] if atd else []) + ([f"<span style='color:#0369A1;'>{cpd} CAP</span>"] if cpd else []) + ([f"<span style='color:#6D28D9;'>{format_hours_str(std)}h ST</span>"] if std else [])
            d_hdrs.append(f"<div>{SHORT_DAYS_ES[i]} {do.day}-{MONTHS_ES[do.month - 1]}</div>" + (f"<div style='font-size:10px;font-weight:700;'>{' · '.join(sb)}</div>" if sb else ""))

        iss_eids = {i["emp_id"] for i in rule_issues if i["emp_id"]}
        femps = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
        if csel != "TODOS":
            femps = [e for e in femps if e["cargo"] == csel]
        if sq.strip():
            q = sq.strip().lower()
            femps = [e for e in femps if q in e["nombre"].lower() or q in e["codigo"].lower()]
        if only_al:
            femps = [e for e in femps if e["id"] in iss_eids]
        if only_cs:
            femps = [e for e in femps if any(c.get("is_cap") or c.get("is_ot") or float(c.get("ot_hours", 0)) > 0 for c in active_week["assignments"].get(e["id"], []))]

        ths = "<th class='pt-th'>CODIGO</th><th class='pt-th'>NOMBRE</th><th class='pt-th'>CARGO</th>" + ("<th class='pt-th'>SEM ANT (Dom / L)</th><th class='pt-th'>DÍAS P/ L Y ROT.</th>" if show_pr else "") + "".join(f"<th class='pt-thd'>{dh}</th>" for dh in d_hdrs)
        rhtml = []
        for e in femps:
            r = active_week["assignments"].get(e["id"], [parse_raw_cell("") for _ in range(7)])
            eoth = get_emp_week_ot_hours(active_week, e["id"])
            atb = " <span style='color:#9E3889;font-size:10px;font-weight:700;'>· AT</span>" if e["puede_at"] else ""
            otb = f" <span class='pt-b' style='background:#EDE9FE;color:#5B21B6;'>+{format_hours_str(eoth)}h ST</span>" if eoth > 0 else ""
            tc = f"<td class='pt-td' style='font-family:monospace;font-weight:600;'>{esc(e['codigo'])}</td><td class='pt-td' style='font-weight:600;'>{esc(e['nombre'])}{atb}{otb}</td><td class='pt-td' style='color:#475569;'>{esc(e['cargo'])}</td>"
            if show_pr:
                sa, rt = get_prev_ref_summary(e["id"], active_week, prev_week, r, rules)
                tc += f"<td class='pt-td' style='font-size:11px;color:#475569;'>{esc(sa)}</td><td class='pt-td' style='font-size:11px;color:#0F172A;'>{esc(rt)}</td>"
            for di in range(7):
                c = r[di]
                bg, fg, _ = get_cell_colors(c)
                hot = c.get("is_ot") or float(c.get("ot_hours", 0)) > 0
                err = any(i["emp_id"] == e["id"] and i["day_idx"] == di for i in rule_issues)
                brd = "2px solid #DC2626" if err else ("2px solid #7C3AED" if hot else "1px solid #CBD5E1")
                dt_str = c.get("base") or c.get("raw") or "—"
                if c.get("is_at") and dt_str not in SPECIAL_STATES:
                    dt_str += " AT"
                cap_t = " <span class='pt-b' style='background:#0369A1;color:#FFF;'>CAP</span>" if c.get("is_cap") else ""
                ot_t = f" <span class='pt-b' style='background:#5B21B6;color:#FFF;'>{('+' + format_hours_str(c['ot_hours']) + 'h ') if float(c.get('ot_hours', 0)) > 0 else ''}ST</span>" if hot else ""
                tc += f"<td class='pt-cell' style='border:{brd};background:{bg};color:{fg};'>{esc(dt_str)}{cap_t}{ot_t}{' 🔒' if c.get('locked') else ''}</td>"
            rhtml.append(f"<tr>{tc}</tr>")
        st.markdown(f"{TABLE_CSS}<div class='pt-wrap'><table class='pt-tbl'><thead><tr>{ths}</tr></thead><tbody>{''.join(rhtml)}</tbody></table></div>", unsafe_allow_html=True)

        b1, b2 = st.columns([3, 1.4])
        b1.caption(f"Mostrando {len(femps)} de {sum(1 for e in employees if e['activo'])} colaboradores activos.")
        if b2.button("Re-rotar semana actual", key="t1_rerotate_btn", use_container_width=True):
            reg, at_c = trigger_rerotate_active_week(employees, role_configs, rules)
            if reg:
                st.success(f"Semana '{reg['label']}' re-rotada ({at_c} turno(s) AT).")
                st.rerun()

        st.divider()
        render_uncovered_tasks_grid("t1_grid", active_week, employees, role_configs)
        render_overtime_manager("t1_ot", active_week, active_idx, employees, role_configs)

        with st.expander("➕ Agregar novedad por rango (Vacaciones, Suspensión, Libre, Incapacidad, Permiso)"):
            render_novedad_form("t1_nov", employees, active_week["start_date"], True, True)
        with st.expander("✏️ Editar turno, horas ST o novedad puntual de un colaborador (uno o varios días)"):
            render_inline_week_cell_editor("t1_ed", active_week, employees, role_configs, False)

        if rule_issues:
            st.subheader(f"Alertas de descanso y rachas ({len(rule_issues)})")
            for iss in rule_issues:
                st.warning(iss["msg"])

with tab2:
    if not has_weeks:
        render_no_active_week_reminder("Rotación y Descansos")
    else:
        st.subheader("Análisis de Días para Descanso (L) y Rotación Tras Días Libres")
        base_ref = weeks[-1]
        bsig = json.dumps({"base": base_ref["assignments"], "bd": base_ref["start_date"], "emps": [(e["id"], e["cargo"], e["activo"], e["puede_at"]) for e in employees], "cfg": role_configs, "rules": rules, "novs": st.session_state["scheduled_novedades"], "off": st.session_state["preview_seed_offset"]}, sort_keys=True, default=str)
        if st.session_state["preview_draft_week"] is None:
            st.session_state["preview_draft_week"], _ = generate_next_week(base_ref, employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], seed_offset=st.session_state["preview_seed_offset"], history_weeks=weeks)
            st.session_state["preview_draft_sig"], st.session_state["preview_dirty"] = bsig, False
        elif st.session_state["preview_draft_sig"] != bsig:
            if st.session_state.get("preview_dirty"):
                wc1, wc2 = st.columns([3.5, 1.5])
                wc1.warning("Tienes ediciones manuales en la propuesta actual y cambiaron reglas o novedades. Se conservaron tus cambios manuales.")
                if wc2.button("Regenerar propuesta", key="t2_force_regen"):
                    st.session_state["preview_draft_week"], st.session_state["preview_dirty"] = None, False
                    st.rerun()
            else:
                st.session_state["preview_draft_week"], _ = generate_next_week(base_ref, employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], seed_offset=st.session_state["preview_seed_offset"], history_weeks=weeks)
                st.session_state["preview_draft_sig"] = bsig

        pw = st.session_state["preview_draft_week"]
        m_act, m_pre = f"Semana Activa ({format_week_date_range(active_week['start_date'])})", f"Previsualizar Siguiente ({format_week_date_range(pw['start_date'])})"
        is_prev = st.radio("Modo de visualización", [m_act, m_pre], index=(0 if prev_week else 1), horizontal=True, key="t2_mode_radio") == m_pre

        p1, p2, p3, p4, p5 = st.columns([1.0, 1.0, 1.2, 1.4, 1.8])
        p1.number_input("Mín. días trabajados entre L", 3, 6, value=int(rules["min_work_between_off"]), key="t2_min_work", on_change=sync_rule_callback, args=("min_work_between_off", "t2_min_work", "t4_min_work"))
        p2.number_input("Máx. días seguidos sin descanso", 5, 10, value=int(rules["max_consecutive"]), key="t2_max_cons", on_change=sync_rule_callback, args=("max_consecutive", "t2_max_cons", "t4_max_cons"))
        with p3:
            st.write("")
            st.write("")
            st.checkbox("Rotar turno después de L", value=bool(rules["rotate_after_off"]), key="t2_rot", on_change=sync_rule_callback, args=("rotate_after_off", "t2_rot", "t4_rot_off"))
        with p4:
            st.write("")
            st.write("")
            if is_prev and st.button("🔄 Rotar Nueva Semana", key="t2_rot_p", use_container_width=True):
                csig, co = json.dumps(pw["assignments"], sort_keys=True), int(st.session_state["preview_seed_offset"])
                chosen = co + 1
                for step in range(1, 9):
                    cw, _ = generate_next_week(base_ref, employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], seed_offset=co + step, history_weeks=weeks)
                    if json.dumps(cw["assignments"], sort_keys=True) != csig:
                        chosen = co + step
                        break
                st.session_state["preview_seed_offset"] = chosen
                st.session_state["preview_draft_sig"] = st.session_state["preview_draft_week"] = None
                st.session_state["preview_dirty"] = False
                st.rerun()
            elif not is_prev and st.button("🔄 Re-rotar Semana Actual", key="t2_rerot_a", use_container_width=True):
                reg, at_c = trigger_rerotate_active_week(employees, role_configs, rules)
                if reg:
                    st.success(f"Semana '{reg['label']}' re-rotada ({at_c} AT).")
                    st.rerun()
        with p5:
            st.write("")
            st.write("")
            if is_prev and st.button(f"💾 Guardar {pw['label']}", type="primary", key="t2_save_p", use_container_width=True):
                push_undo(f"Guardar {pw['label']}")
                st.session_state["weeks"].append(copy.deepcopy(pw))
                st.session_state["active_week_idx"] = len(st.session_state["weeks"]) - 1
                st.session_state["preview_seed_offset"] = 0
                st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
                st.session_state["preview_dirty"] = False
                st.rerun()

        with st.expander(f"📅 Novedades programadas ({len(st.session_state['scheduled_novedades'])})"):
            for idx_n, nov in enumerate(st.session_state["scheduled_novedades"]):
                en = next((e for e in employees if e["id"] == nov["emp_id"]), None)
                nc1, nc2 = st.columns([5, 1])
                bgn, fgn, bdn = get_novedad_badge_colors(nov["tipo"])
                nc1.markdown(f"<div style='padding:6px 10px;border-radius:6px;background:{bgn};color:{fgn};border:1px solid {bdn};font-size:12px;'><strong>{esc(f'{en[\"codigo\"]} {en[\"nombre\"]}' if en else nov['emp_id'])}</strong> · <strong>{esc(nov['tipo'])}</strong> · {esc(nov['start_date'])} → {esc(nov['end_date'])}</div>", unsafe_allow_html=True)
                if nc2.button("Quitar", key=f"t2_del_n_{idx_n}"):
                    push_undo("Quitar novedad")
                    st.session_state["scheduled_novedades"].pop(idx_n)
                    st.session_state["preview_draft_sig"] = None
                    if not st.session_state.get("preview_dirty"):
                        st.session_state["preview_draft_week"] = None
                    st.rerun()
            render_novedad_form("t2_nov", employees, pw["start_date"], False, True)

        ecurr, eprev = (pw if is_prev else active_week), (weeks[-1] if is_prev else prev_week)
        with st.expander(f"✏️ Ajustar manualmente un turno o día libre ({format_week_date_range(ecurr['start_date'])})"):
            render_inline_week_cell_editor("t2_ed", ecurr, employees, role_configs, is_prev)
            if is_prev and st.button("Auto-cubrir AT sobre propuesta editada", key="t2_pat_btn"):
                nwp, cntp = auto_assign_at(ecurr, employees, role_configs, rules, eprev, compute_employee_equity(weeks, employees))
                st.session_state["preview_draft_week"], st.session_state["preview_dirty"] = nwp, True
                st.success(f"Reasignados {cntp} turno(s) AT.")
                st.rerun()

        e_issues = validate_schedule(ecurr, employees, role_configs, rules, eprev)
        analyses = analyze_rotation(ecurr, eprev, employees, role_configs, rules)
        act_an = [a for a in analyses if a["rot_status"] != "ABSENCE"]
        vd = [a["days_before_off"] for a in act_an if a["days_before_off"] is not None]
        prt, crt = (format_week_date_range(eprev["start_date"]) if eprev else None), format_week_date_range(ecurr["start_date"])
        sm1, sm2, sm3, sm4, sm5 = st.columns(5)
        sm1.metric("Ventana comparada", f"{prt} → {crt}" if prt else crt)
        sm2.metric("Promedio días antes de L", f"{round(sum(vd)/len(vd), 1) if vd else 0} días")
        sm3.metric("Rotaciones aplicadas", f"{sum(1 for a in act_an if a['rot_status'] in ('ROTATED_AFTER_L', 'ROTATED_ON_MONDAY'))} / {len(act_an)}")
        sm4.metric("Intervalo fuera de rango", sum(1 for a in act_an if not a["off_ok"]))
        sm5.metric("Alertas en vista", len(e_issues))
        if e_issues:
            with st.expander(f"⚠️ Ver {len(e_issues)} alerta(s) en esta vista"):
                for iss in e_issues:
                    st.warning(iss["msg"])

        fc1, fc2 = st.columns(2)
        c_an = fc1.selectbox("Filtrar cargo", ["TODOS"] + CARGOS_ORDEN, key="t2_cargo")
        o_bad = fc2.checkbox("Mostrar solo sin rotación o alertas", key="t2_only_bad")
        fan = sorted(analyses, key=lambda a: (CARGOS_ORDEN.index(a["emp"]["cargo"]) if a["emp"]["cargo"] in CARGOS_ORDEN else 99, a["emp"]["nombre"]))
        if c_an != "TODOS":
            fan = [a for a in fan if a["emp"]["cargo"] == c_an]
        if o_bad:
            fan = [a for a in fan if not a["off_ok"] or not a["rest_ok"] or a["rot_status"] == "SAME_SHIFT"]

        def strip_html(cells, ws_iso):
            if not cells:
                return "<span style='color:#94A3B8;'>Sin semana previa</span>"
            boxes = []
            for d, c in enumerate(cells):
                bg, fg, brd = get_cell_colors(c)
                b = c.get("base", "")
                tgs = [t for cond, t in ((c.get("is_at"), "AT"), (c.get("is_cap"), "CAP"), (c.get("is_ot") or float(c.get("ot_hours", 0)) > 0, "ST")) if cond]
                ts = "/".join(tgs)
                l1, l2 = ({"L": ("LIBRE", ""), "VACACIONES": ("VAC", ""), "SUSPEND": ("SUSP", ""), "INCAPACIDAD": ("INCAP", ""), "PERMISO": ("PERM", "")}.get(b) or ((b.split("-", 1)[0], f"-{b.split('-', 1)[1]}" + (f" {ts}" if ts else "")) if "-" in b else (b[:6] or "—", ts)))
                ds = format_short_date(add_days_iso(ws_iso, d)) if ws_iso else ""
                boxes.append(f"<div title='{esc(DAYS_ES[d])} {esc(ds)}: {esc(c.get('raw', ''))}' style='min-width:70px;padding:5px 4px;border-radius:5px;background:{bg};color:{fg};border:1px solid {brd};text-align:center;font-family:monospace;line-height:1.15;'><div style='font-size:10px;opacity:0.85;font-weight:700;margin-bottom:2px;white-space:nowrap;'>{esc(f'{SHORT_DAYS_ES[d]} {ds}' if ds else SHORT_DAYS_ES[d])}</div><div style='font-size:11px;font-weight:800;'>{esc(l1)}</div>{f'<div style=\"font-size:10px;font-weight:700;\">{esc(l2)}</div>' if l2 else ''}</div>")
            return "<div style='display:flex;gap:5px;flex-wrap:nowrap;'>" + "".join(boxes) + "</div>"

        crows = []
        for a in fan:
            e = a["emp"]
            dt_t = "—" if a["rot_status"] == "ABSENCE" else (f"{a['days_before_off']} días seg." if a["days_before_off"] is not None else f"Sin L ({a['max_seq']}d)")
            crows.append(
                f"<tr><td class='pt-td' style='min-width:190px;'><div style='font-weight:600;'>{esc(e['codigo'])} {esc(e['nombre'])}</div><div style='font-size:11px;color:#64748B;'>{esc(e['cargo'])}</div></td>"
                f"<td class='pt-td' style='min-width:540px;'>{strip_html(a['prev_cells'], eprev['start_date'] if eprev else None)}</td>"
                f"<td class='pt-td' style='min-width:540px;'>{strip_html(a['curr_cells'], ecurr['start_date'])}</td>"
                f"<td class='pt-td' style='text-align:center;font-weight:700;color:{'#047857' if a['off_ok'] else '#B45309'};'>{esc(dt_t)}</td>"
                f"<td class='pt-td' style='text-align:center;font-weight:700;color:{'#047857' if a['rest_ok'] else '#DC2626'};'>{esc(f'{a[\"rest_hours\"]}h' if a['rest_hours'] is not None else '—')}</td>"
                f"<td class='pt-td' style='color:{'#B45309' if a['rot_status'] == 'SAME_SHIFT' else '#0F172A'};min-width:220px;'>{esc(a['rot_detail'])}</td></tr>"
            )
        p_b = f"<span class='pt-b' style='background:#E2E8F0;color:#1E293B;margin-left:6px;'>{esc(prt)}</span>" if prt else ""
        c_b = f"<span class='pt-b' style='background:#E0F2FE;color:#0C4A6E;margin-left:6px;'>{esc(crt)}</span>"
        st.markdown(f"{TABLE_CSS}<div class='pt-wrap'><table class='pt-tbl'><thead><tr><th class='pt-th'>Colaborador y Cargo</th><th class='pt-th'>Semana Anterior {p_b}</th><th class='pt-th'>{'Nueva Semana Propuesta' if is_prev else 'Semana Actual'} {c_b}</th><th class='pt-th'>Días p/ Descanso</th><th class='pt-th'>Horas en L</th><th class='pt-th'>Rotación tras Día Libre</th></tr></thead><tbody>{''.join(crows)}</tbody></table></div>", unsafe_allow_html=True)

with tab3:
    if not has_weeks:
        render_no_active_week_reminder("Cobertura y Apoyo AT")
    else:
        render_uncovered_tasks_grid("t3_grid", active_week, employees, role_configs)
        render_overtime_manager("t3_ot", active_week, active_idx, employees, role_configs)
        st.divider()
        st.subheader("Detalle Diario de Códigos — Cobertura Técnico de Operaciones y Apoyo AT")
        st.info("Regla activa: El turno de 19:00-27:00 NO puede ser cubierto por personal AT; debe cubrirlo un Técnico de Operaciones directo.")
        tech_cov = get_daily_tech_coverage(active_week, employees, role_configs)
        dsel = DAYS_ES.index(st.selectbox("Seleccionar día", DAYS_ES, index=0, key="t3_day_sel"))
        dc_rows = [r for r in tech_cov if r["day_idx"] == dsel]
        cols_d = st.columns(max(1, len(dc_rows)))
        for idx_c, item in enumerate(dc_rows):
            with cols_d[idx_c]:
                sbg, sfg, stxt = ("#FEE2E2", "#991B1B", f"Falta {item['missing']}") if item["missing"] > 0 else ("#DCFCE7", "#166534", "Cubierto")
                dh = "".join(f"<div style='padding:4px 7px;margin:3px 0;border-radius:4px;background:#EFF6FF;border:1px solid #BFDBFE;font-size:12px;'><strong>{esc(m['codigo'])}</strong> — {esc(m['nombre'])} <span style='color:#1D4ED8;font-size:10px;font-weight:700;'>[Técnico]</span></div>" for m in item["direct_members"])
                ah = "".join(f"<div style='padding:4px 7px;margin:3px 0;border-radius:4px;background:#FDF2F8;border:1px solid #FBCFE8;font-size:12px;'><strong>{esc(m['codigo'])}</strong> — {esc(m['nombre'])} <span style='color:#9E3889;font-size:10px;font-weight:700;'>[AT]</span></div>" for m in item["at_members"])
                mb = (dh + ah) or "<div style='color:#94A3B8;font-size:12px;'>Sin cobertura</div>"
                st.markdown(f"<div style='border:1px solid #CBD5E1;border-radius:8px;padding:12px;background:#FFF;'><div style='display:flex;justify-content:space-between;margin-bottom:6px;'><strong>{esc(item['shift_code'])}</strong><span style='background:{sbg};color:{sfg};padding:2px 8px;border-radius:5px;font-size:11px;font-weight:700;'>{item['total_assigned']}/{item['target']} · {esc(stxt)}</span></div><div style='font-size:11px;color:#64748B;margin-bottom:8px;'>{'Solo Técnico directo' if item['no_at'] else 'Acepta apoyo AT'}</div>{mb}</div>", unsafe_allow_html=True)

        st.divider()
        st.subheader("Resumen Semanal Técnico / AT y Balance de Equidad")
        tcfg = role_configs.get("Técnico de Operaciones", {})
        trows = []
        for s in get_all_cargo_shifts(tcfg):
            rd = {"Turno": f"{s} ({'Solo Técnico' if is_tech_no_at(s) else 'Acepta AT'})", "Meta L-V": get_shift_target_for_day(tcfg, s, 0), "Meta Sáb": get_shift_target_for_day(tcfg, s, 5), "Meta Dom": get_shift_target_for_day(tcfg, s, 6)}
            for d in range(7):
                mc = next((x for x in tech_cov if x["day_idx"] == d and x["shift_code"] == s), None)
                codes = ", ".join([m["codigo"] for m in (mc["direct_members"] if mc else [])] + [f"{m['codigo']}AT" for m in (mc["at_members"] if mc else [])]) or "—"
                rd[SHORT_DAYS_ES[d]] = f"{mc['total_assigned'] if mc else 0}/{get_shift_target_for_day(tcfg, s, d)} [{codes}]"
            trows.append(rd)
        st.dataframe(pd.DataFrame(trows), use_container_width=True, hide_index=True)

        eq_all = compute_employee_equity(weeks, employees)
        st.dataframe(pd.DataFrame([{"Código": e["codigo"], "Nombre": e["nombre"], "Cargo": e["cargo"], "L en Sáb/Dom": eq_all[e["id"]]["weekend_offs"], "Total L": eq_all[e["id"]]["total_offs"], "Nocturnos": eq_all[e["id"]]["night_shifts"], "Apoyos AT": eq_all[e["id"]]["at_shifts"], "Horas ST": round(eq_all[e["id"]]["ot_hours"], 2)} for e in sorted([x for x in employees if x["activo"]], key=lambda x: (CARGOS_ORDEN.index(x["cargo"]) if x["cargo"] in CARGOS_ORDEN else 99, x["nombre"]))]), use_container_width=True, hide_index=True)

with tab4:
    st.subheader("Novedades Programadas")
    render_novedad_form("t4_nov", employees, active_week["start_date"] if active_week else current_monday_iso(), True, has_weeks)
    for idx_n, nov in enumerate(st.session_state["scheduled_novedades"]):
        en = next((e for e in employees if e["id"] == nov["emp_id"]), None)
        c1, c2 = st.columns([5, 1])
        bgn, fgn, bdn = get_novedad_badge_colors(nov["tipo"])
        c1.markdown(f"<div style='padding:6px 10px;border-radius:6px;background:{bgn};color:{fgn};border:1px solid {bdn};font-size:12px;'><strong>{esc(f'{en[\"codigo\"]} {en[\"nombre\"]}' if en else nov['emp_id'])}</strong> · <strong>{esc(nov['tipo'])}</strong> · {esc(nov['start_date'])} → {esc(nov['end_date'])}</div>", unsafe_allow_html=True)
        if c2.button("Eliminar", key=f"t4_del_n_{idx_n}"):
            push_undo("Eliminar novedad")
            st.session_state["scheduled_novedades"].pop(idx_n)
            st.rerun()

    st.divider()
    st.subheader("Reglas Automáticas de Descanso, Equidad y Rotación")
    r1, r2, r3 = st.columns(3)
    r1.number_input("Descanso mínimo entre turnos (h)", 8, 16, value=int(rules["min_rest_between"]), key="t4_min_rest_between", on_change=sync_rule_callback, args=("min_rest_between", "t4_min_rest_between"))
    r2.number_input("Descanso en Día Libre L (h)", 12, 48, value=int(rules["min_rest_off"]), key="t4_min_rest_off", on_change=sync_rule_callback, args=("min_rest_off", "t4_min_rest_off"))
    r3.number_input("Mín. días trabajados entre descansos", 3, 6, value=int(rules["min_work_between_off"]), key="t4_min_work", on_change=sync_rule_callback, args=("min_work_between_off", "t4_min_work", "t2_min_work"))
    r4, r5, r6 = st.columns(3)
    r4.number_input("Máx. días seguidos sin descanso", 5, 10, value=int(rules["max_consecutive"]), key="t4_max_cons", on_change=sync_rule_callback, args=("max_consecutive", "t4_max_cons", "t2_max_cons"))
    r5.checkbox("Rotar turno después del Día Libre (L)", value=bool(rules["rotate_after_off"]), key="t4_rot_off", on_change=sync_rule_callback, args=("rotate_after_off", "t4_rot_off", "t2_rot"))
    r6.checkbox("Auto-asignar cobertura AT al generar semana", value=bool(rules["auto_assign_at"]), key="t4_auto_at", on_change=sync_rule_callback, args=("auto_assign_at", "t4_auto_at"))
    r7, r8 = st.columns(2)
    r7.checkbox("Evitar apoyo AT en días de capacitación (CAP)", value=bool(rules.get("avoid_at_on_cap", True)), key="t4_avoid_at_cap", on_change=sync_rule_callback, args=("avoid_at_on_cap", "t4_avoid_at_cap"))
    r8.checkbox("Priorizar equidad multi-semana", value=bool(rules.get("use_equity", True)), key="t4_use_eq", on_change=sync_rule_callback, args=("use_equity", "t4_use_eq"))

    st.divider()
    st.subheader("Gestión de Turnos, Sobretiempo por Posición y Meta Diaria por Cargo")
    for cargo in CARGOS_ORDEN:
        cfg = role_configs[cargo]
        with st.expander(cargo, expanded=True):
            ot1, ot2 = st.columns([1.8, 1.4])
            cfg["overtime_enabled"] = ot1.checkbox("Habilitar posición para Sobretiempo (ST)", value=bool(cfg.get("overtime_enabled", True)), key=f"t4_ot_en_{cargo}")
            cfg["overtime_default_hours"] = float(ot2.number_input("Horas ST por defecto", 0.5, 24.0, value=float(cfg.get("overtime_default_hours", 4.0)), step=0.5, key=f"t4_ot_defh_{cargo}"))
            a1, a2, a3, a4, a5 = st.columns([2.0, 0.8, 0.8, 0.8, 1.0])
            nsr = a1.text_input("Nuevo turno (HH:MM-HH:MM)", placeholder="Ej. 07:00-15:00", key=f"t4_ns_{cargo}")
            nwk, nsa, nsu = int(a2.number_input("Lun–Vie", 0, 20, value=1, key=f"t4_nwk_{cargo}")), int(a3.number_input("Sáb", 0, 20, value=1, key=f"t4_nsa_{cargo}")), int(a4.number_input("Dom", 0, 20, value=1, key=f"t4_nsu_{cargo}"))
            if a5.button("Crear turno", key=f"t4_add_{cargo}", use_container_width=True):
                norm = normalize_shift_code(nsr)
                if not norm:
                    st.error("Usa formato HH:MM-HH:MM.")
                else:
                    if norm not in cfg["rotation_pool"]:
                        cfg["rotation_pool"].append(norm)
                    cfg["daily_targets"][norm], cfg.setdefault("saturday_targets", {})[norm], cfg.setdefault("sunday_targets", {})[norm] = nwk, nsa, nsu
                    st.rerun()
            s_all = get_all_cargo_shifts(cfg)
            for s in s_all:
                cu, cd, cn, cr, cw, csa, csu, cdl = st.columns([0.45, 0.45, 1.4, 0.7, 0.9, 0.9, 0.9, 0.55])
                if cu.button("↑", key=f"up_{cargo}_{s}", disabled=(s not in cfg["rotation_pool"] or cfg["rotation_pool"].index(s) == 0)):
                    p = cfg["rotation_pool"].index(s)
                    cfg["rotation_pool"][p - 1], cfg["rotation_pool"][p] = cfg["rotation_pool"][p], cfg["rotation_pool"][p - 1]
                    st.rerun()
                if cd.button("↓", key=f"dn_{cargo}_{s}", disabled=(s not in cfg["rotation_pool"] or cfg["rotation_pool"].index(s) == len(cfg["rotation_pool"]) - 1)):
                    p = cfg["rotation_pool"].index(s)
                    cfg["rotation_pool"][p + 1], cfg["rotation_pool"][p] = cfg["rotation_pool"][p], cfg["rotation_pool"][p + 1]
                    st.rerun()
                ec = cn.text_input("H", value=s, key=f"rt_{cargo}_{s}", label_visibility="collapsed")
                if cr.button("Ren.", key=f"rb_{cargo}_{s}"):
                    ne = normalize_shift_code(ec)
                    if ne and ne != s:
                        cfg["rotation_pool"] = [ne if x == s else x for x in cfg["rotation_pool"]]
                        for mk in ("daily_targets", "saturday_targets", "sunday_targets"):
                            if s in cfg.setdefault(mk, {}):
                                cfg[mk][ne] = cfg[mk].pop(s)
                        st.rerun()
                cfg["daily_targets"][s] = int(cw.number_input("Lun–Vie", 0, 20, value=int(cfg["daily_targets"].get(s, 0)), key=f"tgt_wk_{cargo}_{s}"))
                cfg.setdefault("saturday_targets", {})[s] = int(csa.number_input("Sáb", 0, 20, value=int(cfg.get("saturday_targets", {}).get(s, cfg["daily_targets"].get(s, 0))), key=f"tgt_sat_{cargo}_{s}"))
                cfg.setdefault("sunday_targets", {})[s] = int(csu.number_input("Dom", 0, 20, value=int(cfg.get("sunday_targets", {}).get(s, cfg["daily_targets"].get(s, 0))), key=f"tgt_sun_{cargo}_{s}"))
                if cdl.button("✕", key=f"ds_{cargo}_{s}", disabled=len(s_all) <= 1):
                    cfg["rotation_pool"] = [x for x in cfg["rotation_pool"] if x != s]
                    for mk in ("daily_targets", "saturday_targets", "sunday_targets"):
                        cfg.get(mk, {}).pop(s, None)
                    st.rerun()

    if st.button("Aplicar reglas y Re-rotar semana activa", type="primary", disabled=not has_weeks, key="t4_apply_rr"):
        reg, at_c = trigger_rerotate_active_week(employees, role_configs, rules)
        if reg:
            st.success(f"Reglas aplicadas ({at_c} AT).")
            st.rerun()

    st.divider()
    st.subheader("Directorio de Personal")
    with st.expander("➕ Agregar colaborador"):
        ne1, ne2, ne3, ne4, ne5 = st.columns([1.0, 2.0, 1.8, 1.0, 1.0])
        ncod, nnom, ncar, nat = ne1.text_input("Código", key="t4_ne_c"), ne2.text_input("Nombre", key="t4_ne_n"), ne3.selectbox("Cargo", CARGOS_ORDEN, key="t4_ne_ca"), ne4.checkbox("AT", key="t4_ne_at")
        if ne5.button("Agregar", type="primary", key="t4_ne_b", use_container_width=True):
            cc, nc = ncod.strip(), nnom.strip()
            if cc and nc and not any(x["codigo"] == cc for x in employees):
                employees.append({"id": cc, "codigo": cc, "nombre": nc, "cargo": ncar, "puede_at": bool(nat and ncar in ("Analista de Operaciones", "Auxiliar de Operaciones")), "activo": True})
                for w in st.session_state["weeks"]:
                    w["assignments"].setdefault(cc, [parse_raw_cell("") for _ in range(7)])
                st.rerun()
            else:
                st.error("Verifica código único y nombre.")
    df1, df2, df3 = st.columns([2.0, 1.6, 1.2])
    dq, dc, ds = df1.text_input("Buscar", key="t4_dq").strip().lower(), df2.selectbox("Cargo", ["TODOS"] + CARGOS_ORDEN, key="t4_dc"), df3.selectbox("Estado", ["Todos", "Solo Activos", "Solo Desactivados"], key="t4_ds")
    dlist = sorted(employees, key=lambda x: (CARGOS_ORDEN.index(x["cargo"]) if x["cargo"] in CARGOS_ORDEN else 99, x["nombre"]))
    dlist = [x for x in dlist if (dc == "TODOS" or x["cargo"] == dc) and (ds == "Todos" or (ds == "Solo Activos" and x["activo"]) or (ds == "Solo Desactivados" and not x["activo"])) and (not dq or dq in x["nombre"].lower() or dq in x["codigo"].lower())]
    for e in dlist:
        ec1, ec2, ec3, ec4, ec5 = st.columns([0.8, 2.0, 1.9, 1.1, 1.1])
        ec1.write(e["codigo"])
        ec2.write(e["nombre"] if e["activo"] else f"~~{e['nombre']}~~ _(Desactivado)_")
        ec3.write(e["cargo"])
        if e["cargo"] in ("Analista de Operaciones", "Auxiliar de Operaciones") and e["activo"]:
            e["puede_at"] = ec4.checkbox("AT", value=e["puede_at"], key=f"t4_at_{e['id']}")
        else:
            ec4.caption("—")
        if ec5.button("Desactivar" if e["activo"] else "Reactivar", key=f"t4_tg_{e['id']}", use_container_width=True):
            e["activo"] = not e["activo"]
            st.rerun()

with tab5:
    st.subheader("Cargar Programación (Excel o Pegado)")
    ic1, ic2 = st.columns([1.4, 2.6])
    imp_iso = ic1.date_input("Lunes de inicio", value=dt.date.fromisoformat(current_monday_iso())).strftime("%Y-%m-%d")
    merge_m = ic2.radio("Modo de importación", ["Agregar / actualizar semana (conservar historial)", "Reemplazar todo e iniciar desde cero"], index=(0 if has_weeks else 1), horizontal=True, key="t5_mode").startswith("Agregar")
    cu, cp = st.columns(2)
    with cu:
        uf = st.file_uploader("Subir Excel (.xlsx / .xlsm / .xls)", type=["xlsx", "xlsm", "xls"])
        if uf is not None and st.button("Cargar archivo Excel", type="primary"):
            try:
                ne, nw = parse_dataframe_to_roster(pd.read_excel(uf), imp_iso)
                commit_imported_roster(ne, nw, merge_m)
                st.success(f"Cargados {len(ne)} colaboradores.")
                st.rerun()
            except Exception as exc:
                st.error(f"Error: {exc}")
    with cp:
        pt = st.text_area("Pegar desde Excel (Ctrl+C / Ctrl+V)", height=160)
        if st.button("Cargar tabla pegada", type="primary"):
            try:
                ne, nw = parse_pasted_text_to_roster(pt, imp_iso)
                commit_imported_roster(ne, nw, merge_m)
                st.success(f"Cargados {len(ne)} colaboradores.")
                st.rerun()
            except Exception as exc:
                st.error(f"Error: {exc}")

    st.divider()
    st.subheader("Respaldo Completo (.json) y Plantilla")
    bk1, bk2, bk3 = st.columns([1.4, 1.4, 2.2])
    bk1.download_button("⬇️ Descargar respaldo (.json)", data=export_workspace_json_bytes(), file_name=f"Respaldo_Turnos_{dt.date.today().isoformat()}.json", mime="application/json", use_container_width=True)
    bk2.download_button("📄 Plantilla Excel (.xlsx)", data=export_empty_template_bytes(), file_name="Plantilla_Horarios.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    uj = bk3.file_uploader("Restaurar respaldo (.json)", type=["json"], key="t5_uj")
    if uj is not None and bk3.button("Restaurar JSON ahora", type="primary", key="t5_rj"):
        try:
            import_workspace_json_bytes(uj.getvalue())
            st.success("Respaldo restaurado.")
            st.rerun()
        except Exception as exc:
            st.error(f"Error: {exc}")

    st.divider()
    cs, cr = st.columns(2)
    if cs.button("Cargar plantilla de ejemplo", key="t5_seed", use_container_width=True):
        push_undo("Cargar ejemplo")
        st.session_state["employees"], st.session_state["weeks"], st.session_state["active_week_idx"] = copy.deepcopy(SEED_EMPLOYEES), [seed_week()], 0
        st.session_state["rerotate_offset"] = st.session_state["preview_seed_offset"] = 0
        st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
        st.session_state["preview_dirty"] = False
        st.rerun()
    if cr.button("Restaurar valores por defecto", key="t5_rst", use_container_width=True):
        st.session_state["role_configs"], st.session_state["rules"] = copy.deepcopy(DEFAULT_ROLE_CONFIGS), copy.deepcopy(DEFAULT_RULES)
        st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
        st.session_state["preview_dirty"] = False
        st.rerun()
