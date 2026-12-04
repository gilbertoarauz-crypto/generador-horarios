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
OT_MODES = [
  "Extender después del turno (+ salida)",
  "Extender antes del turno (- entrada)",
  "Cubrir en Día Libre (L) con ST",
  "Solo bloque ST en posición (sin colaborador)",
]

TABLE_CSS = """<style>
.pt-wrap{overflow-x:auto;border:1px solid #CBD5E1;border-radius:8px;background:#FFFFFF;margin-bottom:8px;}
.pt-tbl{border-collapse:collapse;width:100%;font-family:system-ui,-apple-system,sans-serif;font-size:12px;}
.pt-th{padding:9px 10px;border:1px solid #CBD5E1;background:#F1F5F9;color:#0F172A;font-size:12px;text-align:left;white-space:nowrap;}
.pt-thd{padding:9px 10px;border:1px solid #CBD5E1;background:#F1F5F9;color:#0F172A;font-size:12px;text-align:center;min-width:142px;white-space:nowrap;}
.pt-td{padding:7px 9px;border:1px solid #CBD5E1;white-space:nowrap;}
.pt-code{padding:7px 9px;border:1px solid #CBD5E1;font-family:monospace;font-weight:600;white-space:nowrap;}
.pt-ref{padding:7px 9px;border:1px solid #CBD5E1;font-size:11px;white-space:nowrap;}
.pt-cell{min-width:142px;height:42px;padding:7px 10px;text-align:center;font-weight:800;font-size:13px;white-space:nowrap;line-height:1.2;}
.pt-st-sub{font-size:10px;font-weight:800;color:#4C1D95;background:rgba(255,255,255,0.85);border-radius:4px;padding:1px 5px;margin-top:2px;display:inline-block;}
.pt-gcell{min-width:136px;padding:7px 8px;border:1px solid #CBD5E1;text-align:center;vertical-align:middle;font-size:11px;line-height:1.3;}
.pt-badge-miss{display:inline-block;padding:2px 7px;border-radius:4px;background:#FEE2E2;color:#991B1B;border:1px solid #FCA5A5;font-weight:700;font-size:11px;}
.pt-badge-ok{display:inline-block;padding:2px 7px;border-radius:4px;background:#DCFCE7;color:#166534;border:1px solid #86EFAC;font-weight:700;font-size:11px;}
.pt-badge-ot{display:inline-block;padding:2px 6px;border-radius:4px;background:#EDE9FE;color:#5B21B6;border:1px solid #C4B5FD;font-weight:700;font-size:10px;margin-top:3px;}
.pt-badge-part{display:inline-block;padding:2px 7px;border-radius:4px;background:#FEF3C7;color:#92400E;border:1px solid #FCD34D;font-weight:700;font-size:11px;}
.pt-card{border:1px solid #CBD5E1;border-radius:8px;padding:12px;background:#FFFFFF;height:100%;}
.pt-strip{display:flex;gap:5px;flex-wrap:nowrap;}
.pt-sbox{min-width:70px;padding:5px 4px;border-radius:5px;text-align:center;font-family:monospace;line-height:1.15;}
</style>"""


def _rc(pool, targets, ot_en=True, ot_h=4.0):
  return {
    "rotation_pool": list(pool),
    "daily_targets": dict(targets),
    "saturday_targets": dict(targets),
    "sunday_targets": dict(targets),
    "overtime_enabled": ot_en,
    "overtime_default_hours": ot_h,
  }


DEFAULT_ROLE_CONFIGS = {
  "Analista de Operaciones": _rc(["19:00-27:00", "11:00-19:00", "06:00-15:00", "03:00-11:00"], {"19:00-27:00": 1, "11:00-19:00": 1, "06:00-15:00": 0, "03:00-11:00": 1}),
  "Auxiliar de Operaciones": _rc(["19:00-27:00", "23:00-31:00", "11:00-19:00", "03:00-11:00"], {"19:00-27:00": 2, "23:00-31:00": 1, "11:00-19:00": 2, "03:00-11:00": 2}),
  "Operador Líder": _rc(["20:00-28:00"], {"20:00-28:00": 1}),
  "Técnico de Operaciones": _rc(["19:00-27:00", "11:00-19:00", "03:00-11:00"], {"19:00-27:00": 1, "11:00-19:00": 2, "03:00-11:00": 2}),
  "Auxiliar de Alistamiento": _rc(["22:00-30:00", "20:00-28:00", "08:00-17:00"], {"22:00-30:00": 1, "20:00-28:00": 1, "08:00-17:00": 1}),
  "Conductor de Operaciones": _rc(["11:00-18:00", "03:00-10:00"], {"11:00-18:00": 1, "03:00-10:00": 1}),
  "Personal de Mantenimiento": _rc(["08:00-17:00"], {"08:00-17:00": 1}, ot_en=False),
}

DEFAULT_RULES = {
  "min_rest_between": 12,
  "min_rest_off": 24,
  "min_work_between_off": 5,
  "max_consecutive": 7,
  "rotate_after_off": True,
  "auto_assign_at": True,
  "avoid_at_on_cap": True,
}

SEED_EMPLOYEES = [
  {"id": c, "codigo": c, "nombre": n, "cargo": ca, "puede_at": bool(at), "activo": True, "puede_st": False, "st_hours": 8.0, "st_cargos": [ca]}
  for c, n, ca, at in [
    ("12896", "Alexis Mojica", "Analista de Operaciones", 1),
    ("13563", "Kathleen Batista", "Analista de Operaciones", 1),
    ("12520", "Keily Agrazal", "Analista de Operaciones", 1),
    ("3332", "Kevin Pitty", "Analista de Operaciones", 0),
    ("669", "Roberto Velarde", "Analista de Operaciones", 0),
    ("4211", "Dariel Cardales", "Auxiliar de Operaciones", 1),
    ("3393", "David Vega", "Auxiliar de Operaciones", 1),
    ("13488", "Edwin Aranda", "Auxiliar de Operaciones", 1),
    ("12717", "Francisco Delgado", "Auxiliar de Operaciones", 1),
    ("12644", "Idelfonso Sánchez", "Auxiliar de Operaciones", 0),
    ("13580", "Juan Patiño", "Auxiliar de Operaciones", 0),
    ("81569", "Kathleen Amat", "Auxiliar de Operaciones", 0),
    ("10142", "Javier Caballero", "Auxiliar de Operaciones", 0),
    ("4607", "Nelson Mojica", "Auxiliar de Operaciones", 1),
    ("759", "Daniel Solis", "Operador Líder", 0),
    ("10043", "Gilberto Torrero", "Operador Líder", 0),
    ("13479", "Edier Barrios", "Técnico de Operaciones", 0),
    ("12560", "Estefany Villamil", "Técnico de Operaciones", 0),
    ("11383", "Kathia Gonzalez", "Técnico de Operaciones", 0),
    ("671", "Luis Guardao", "Técnico de Operaciones", 0),
    ("11889", "Daniel Barría", "Auxiliar de Alistamiento", 0),
    ("13031", "Ismael Caballero", "Auxiliar de Alistamiento", 0),
    ("9939", "Kevin Miranda", "Auxiliar de Alistamiento", 0),
    ("11408", "Luis Castillo", "Auxiliar de Alistamiento", 0),
    ("974", "José De León", "Conductor de Operaciones", 0),
    ("11824", "Raúl Marín", "Conductor de Operaciones", 0),
    ("11200", "Alex González", "Personal de Mantenimiento", 0),
  ]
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


def esc(val):
  return html.escape(str(val or ""), quote=True)


def strip_accents(text):
  return "".join(c for c in unicodedata.normalize("NFD", str(text)) if unicodedata.category(c) != "Mn")


def current_monday_iso():
  today = dt.date.today()
  return (today - dt.timedelta(days=today.weekday())).strftime("%Y-%m-%d")


def format_short_date(iso_str):
  d = dt.date.fromisoformat(iso_str)
  return f"{d.day}-{MONTHS_ES[d.month - 1]}"


def add_days_iso(iso_str, days):
  return (dt.date.fromisoformat(iso_str) + dt.timedelta(days=days)).strftime("%Y-%m-%d")


def format_week_date_range(monday_iso):
  return f"{format_short_date(monday_iso)} — {format_short_date(add_days_iso(monday_iso, 6))}"


def week_label_from_monday(monday_iso):
  return f"Semana {format_week_date_range(monday_iso)}"


def fmt_hours(val):
  v = round(float(val or 0), 2)
  return str(int(v)) if v.is_integer() else f"{v:g}"


def mins_to_hhmm(mins):
  return f"{int(mins) // 60:02d}:{int(mins) % 60:02d}"


def parse_raw_cell(raw_val, locked=False, ot_hours=0.0):
  clean = re.sub(r"\s+", " ", str(raw_val or "").strip())
  upper = clean.upper()
  if not clean or upper in ("L", "LIBRE"):
    b = "L" if upper in ("L", "LIBRE") else ""
    return {"raw": b, "base": b, "is_at": False, "is_cap": False, "ot_hours": 0.0, "start_min": None, "end_min": None, "locked": locked}
  for kw, st_lbl in [("VAC", "VACACIONES"), ("SUSP", "SUSPEND"), ("INCAP", "INCAPACIDAD"), ("PERM", "PERMISO")]:
    if kw in upper:
      return {"raw": st_lbl, "base": st_lbl, "is_at": False, "is_cap": False, "ot_hours": 0.0, "start_min": None, "end_min": None, "locked": True}
  is_at = bool(re.search(r"\bAT\b", upper))
  is_cap = bool(re.search(r"\bCAP\b", upper))
  parsed_ot = float(ot_hours or 0.0)
  m_st = re.search(r"\bST(?:\s*\+?\s*(\d+(?:[.,]\d+)?)H?)?\b", upper)
  if parsed_ot <= 0 and m_st and m_st.group(1):
    parsed_ot = float(m_st.group(1).replace(",", "."))
  m = re.search(r"(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})", upper)
  if m:
    sh, sm, eh, em = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
    base = f"{sh:02d}:{sm:02d}-{eh:02d}:{em:02d}"
    s_min, e_min = sh * 60 + sm, eh * 60 + em
    if e_min <= s_min:
      e_min += 1440
    return {"raw": clean, "base": base, "is_at": is_at, "is_cap": is_cap, "ot_hours": round(parsed_ot, 2), "start_min": s_min, "end_min": e_min, "locked": locked}
  return {"raw": clean, "base": clean, "is_at": is_at, "is_cap": is_cap, "ot_hours": round(parsed_ot, 2), "start_min": None, "end_min": None, "locked": locked}


def normalize_shift_code(code_str):
  m = re.search(r"(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})", str(code_str or "").strip())
  if not m:
    return None
  return f"{int(m.group(1)):02d}:{int(m.group(2)):02d}-{int(m.group(3)):02d}:{int(m.group(4)):02d}"


def format_cell_raw(base, is_at=False, is_cap=False, ot_hours=0.0):
  if not base:
    return ""
  if base in SPECIAL_STATES:
    return base
  tags = [t for t, ok in [("AT", is_at), ("CAP", is_cap)] if ok]
  out = f"{base} {'/'.join(tags)}" if tags else base
  if float(ot_hours or 0.0) > 0:
    out += f" ST {fmt_hours(ot_hours)}h"
  return out


def is_work_shift(cell):
  return bool(cell and cell.get("base") and cell["base"] not in SPECIAL_STATES and cell.get("start_min") is not None)


def is_absence_state(cell):
  return bool(cell and cell.get("base") in ("VACACIONES", "SUSPEND", "INCAPACIDAD", "PERMISO"))


def is_tech_no_at(shift_code):
  m = re.match(r"^(\d{1,2}):(\d{2})", str(shift_code or "").strip())
  return bool(m and int(m.group(1)) == 19 and int(m.group(2)) == 0)


def covers_shift_window(cell, target_shift):
  if not is_work_shift(cell):
    return False
  if cell["base"] == target_shift:
    return True
  p = parse_raw_cell(target_shift)
  return p["start_min"] is not None and p["end_min"] is not None and cell["start_min"] <= p["start_min"] and cell["end_min"] >= p["end_min"]


def get_all_cargo_shifts(cfg):
  if not cfg:
    return []
  return list(dict.fromkeys(
    cfg.get("rotation_pool", []) + list(cfg.get("daily_targets", {}).keys())
    + list(cfg.get("saturday_targets", {}).keys()) + list(cfg.get("sunday_targets", {}).keys())
  ))


def get_shift_target_for_day(cfg, shift_code, day_idx):
  if not cfg:
    return 0
  if day_idx == 5 and cfg.get("saturday_targets") and shift_code in cfg["saturday_targets"]:
    return int(cfg["saturday_targets"].get(shift_code, 0))
  if day_idx == 6 and cfg.get("sunday_targets") and shift_code in cfg["sunday_targets"]:
    return int(cfg["sunday_targets"].get(shift_code, 0))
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
  fixed = {
    "L": ("#C6B39A", "#800000", "#A89378"),
    "VACACIONES": ("#FEF3C7", "#92400E", "#D97706"),
    "SUSPEND": ("#DC2626", "#FFFFFF", "#991B1B"),
    "INCAPACIDAD": ("#E2E8F0", "#1E293B", "#94A3B8"),
    "PERMISO": ("#E2E8F0", "#1E293B", "#94A3B8"),
  }
  if base in fixed:
    return fixed[base]
  if (cell or {}).get("is_at"):
    return ("#C850B0", "#000000", "#9E3889")
  prefixes = [
    (("03:",), ("#70AD47", "#800000", "#558733")),
    (("06:", "07:"), ("#B6C3B4", "#800000", "#92A390")),
    (("08:",), ("#D9D9D9", "#000000", "#AEAEAE")),
    (("11:",), ("#CC9900", "#800000", "#9E7600")),
    (("13:",), ("#C850B0", "#800000", "#9E3889")),
    (("19:",), ("#8E9FB4", "#800000", "#6C7F96")),
    (("20:",), ("#25A9D8", "#800000", "#1885AD")),
    (("22:",), ("#949494", "#7A0000", "#6E6E6E")),
    (("23:",), ("#B6BE5F", "#800000", "#8E9640")),
  ]
  for pfx, col in prefixes:
    if base.startswith(pfx):
      return col
  if float((cell or {}).get("ot_hours", 0.0) or 0.0) > 0:
    return ("#DDD6FE", "#4C1D95", "#8B5CF6")
  sm = (cell or {}).get("start_min")
  if sm is not None:
    h = sm // 60
    for limit, col in [(5, prefixes[0][1]), (8, prefixes[1][1]), (10, prefixes[2][1]), (13, prefixes[3][1]), (18, prefixes[4][1]), (20, prefixes[5][1]), (22, prefixes[6][1]), (23, prefixes[7][1])]:
      if h < limit:
        return col
    return prefixes[8][1]
  return ("#E2E8F0", "#0F172A", "#94A3B8")


def get_novedad_badge_colors(tipo):
  return {
    "VACACIONES": ("#FEF3C7", "#92400E", "#FCD34D"),
    "SUSPEND": ("#FEE2E2", "#991B1B", "#FCA5A5"),
    "L": ("#FCE4D6", "#9A3412", "#FDBA74"),
    "INCAPACIDAD": ("#F3E8FF", "#6B21A8", "#D8B4FE"),
  }.get(tipo, ("#E0F2FE", "#075985", "#7DD3FC"))


def ensure_week_struct(week):
  if week is not None and "overtime_plans" not in week:
    week["overtime_plans"] = []
  return week


def ensure_employee_struct(emp):
  if not emp:
    return emp
  emp.setdefault("puede_at", False)
  emp.setdefault("activo", True)
  emp.setdefault("puede_st", False)
  emp.setdefault("st_hours", 8.0)
  fallback_c = [emp["cargo"]] if emp.get("cargo") in CARGOS_ORDEN else [CARGOS_ORDEN[0]]
  st_c = emp.get("st_cargos")
  if not isinstance(st_c, list) or not st_c:
    emp["st_cargos"] = fallback_c
  else:
    valid = [c for c in st_c if c in CARGOS_ORDEN]
    emp["st_cargos"] = valid if valid else fallback_c
  return emp


def seed_week():
  return {
    "id": "week_2026-10-26",
    "start_date": "2026-10-26",
    "label": week_label_from_monday("2026-10-26"),
    "assignments": {eid: [parse_raw_cell(x) for x in row] for eid, row in SEED_WEEK_RAW.items()},
    "overtime_plans": [],
  }


def init_state():
  defaults = [
    ("employees", lambda: copy.deepcopy(SEED_EMPLOYEES)),
    ("weeks", lambda: []),
    ("active_week_idx", lambda: 0),
    ("role_configs", lambda: copy.deepcopy(DEFAULT_ROLE_CONFIGS)),
    ("rules", lambda: copy.deepcopy(DEFAULT_RULES)),
    ("scheduled_novedades", lambda: []),
    ("rerotate_offset", lambda: 0),
    ("preview_seed_offset", lambda: 0),
    ("preview_draft_week", lambda: None),
    ("preview_draft_sig", lambda: None),
    ("preview_dirty", lambda: False),
    ("undo_stack", lambda: []),
  ]
  for k, fn in defaults:
    if k not in st.session_state:
      st.session_state[k] = fn()
  for e in st.session_state["employees"]:
    ensure_employee_struct(e)
  for w in st.session_state["weeks"]:
    ensure_week_struct(w)
  for cargo, cfg in st.session_state["role_configs"].items():
    cfg.setdefault("overtime_enabled", DEFAULT_ROLE_CONFIGS.get(cargo, {}).get("overtime_enabled", True))
    cfg.setdefault("overtime_default_hours", DEFAULT_ROLE_CONFIGS.get(cargo, {}).get("overtime_default_hours", 4.0))
  for k, v in DEFAULT_RULES.items():
    st.session_state["rules"].setdefault(k, v)


def push_undo(label):
  stack = st.session_state.setdefault("undo_stack", [])
  stack.append({"label": label, "weeks": copy.deepcopy(st.session_state["weeks"]), "active_week_idx": st.session_state["active_week_idx"]})
  if len(stack) > 15:
    stack.pop(0)


def pop_undo():
  stack = st.session_state.get("undo_stack", [])
  if not stack:
    return None
  snap = stack.pop()
  st.session_state["weeks"] = snap["weeks"]
  st.session_state["active_week_idx"] = min(snap["active_week_idx"], max(0, len(snap["weeks"]) - 1))
  st.session_state["preview_draft_sig"] = None
  return snap["label"]


def sync_widget_state_to_configs():
  rules = st.session_state["rules"]
  for rk, wk in [
    ("min_rest_between", "t4_min_rest_between"), ("min_rest_off", "t4_min_rest_off"),
    ("min_work_between_off", "t4_min_work"), ("max_consecutive", "t4_max_cons"),
    ("rotate_after_off", "t4_rot_off"), ("auto_assign_at", "t4_auto_at"), ("avoid_at_on_cap", "t4_avoid_cap"),
  ]:
    if wk in st.session_state:
      rules[rk] = st.session_state[wk]
  for cargo, cfg in st.session_state["role_configs"].items():
    if f"t4_ot_en_{cargo}" in st.session_state:
      cfg["overtime_enabled"] = bool(st.session_state[f"t4_ot_en_{cargo}"])
    if f"t4_ot_hrs_{cargo}" in st.session_state:
      cfg["overtime_default_hours"] = float(st.session_state[f"t4_ot_hrs_{cargo}"])
    for s in get_all_cargo_shifts(cfg):
      if f"tgt_wk_{cargo}_{s}" in st.session_state:
        cfg["daily_targets"][s] = int(st.session_state[f"tgt_wk_{cargo}_{s}"])
      if f"tgt_sat_{cargo}_{s}" in st.session_state:
        cfg.setdefault("saturday_targets", {})[s] = int(st.session_state[f"tgt_sat_{cargo}_{s}"])
      if f"tgt_sun_{cargo}_{s}" in st.session_state:
        cfg.setdefault("sunday_targets", {})[s] = int(st.session_state[f"tgt_sun_{cargo}_{s}"])
  for emp in st.session_state.get("employees", []):
    ensure_employee_struct(emp)
    eid = emp["id"]
    if f"t4_st_en_{eid}" in st.session_state:
      emp["puede_st"] = bool(st.session_state[f"t4_st_en_{eid}"])
    if f"t4_st_hrs_{eid}" in st.session_state:
      emp["st_hours"] = float(st.session_state[f"t4_st_hrs_{eid}"])
    if f"t4_st_cargos_{eid}" in st.session_state:
      sel_c = [c for c in st.session_state[f"t4_st_cargos_{eid}"] if c in CARGOS_ORDEN]
      emp["st_cargos"] = sel_c if sel_c else ([emp["cargo"]] if emp.get("cargo") in CARGOS_ORDEN else [CARGOS_ORDEN[0]])


def apply_novedad_to_week(week, nov):
  start_d = dt.date.fromisoformat(week["start_date"])
  nov_s, nov_e = dt.date.fromisoformat(nov["start_date"]), dt.date.fromisoformat(nov["end_date"])
  new_week = copy.deepcopy(week)
  applied = 0
  for d in range(7):
    if nov_s <= start_d + dt.timedelta(days=d) <= nov_e:
      row = new_week["assignments"].setdefault(nov["emp_id"], [parse_raw_cell("") for _ in range(7)])
      row[d] = parse_raw_cell(nov["tipo"], locked=True)
      applied += 1
  return new_week, applied


def get_rest_hours_gap(prev_cell, next_cell):
  if not is_work_shift(prev_cell) or not is_work_shift(next_cell):
    return None
  return round((next_cell["start_min"] + 1440 - prev_cell["end_min"]) / 60.0, 1)


def get_rest_hours_across_day_off(prev_cell, next_cell):
  if not is_work_shift(prev_cell) or not is_work_shift(next_cell):
    return None
  return round((next_cell["start_min"] + 2880 - prev_cell["end_min"]) / 60.0, 1)


def is_transition_valid(prev_shift_str, prev_offset, cand_str, cand_day, crossed_off, rules):
  if not prev_shift_str:
    return True
  wp, wn = parse_raw_cell(prev_shift_str), parse_raw_cell(cand_str)
  if wp["start_min"] is None or wn["start_min"] is None:
    return True
  rest_h = (cand_day * 1440 + wn["start_min"] - (prev_offset * 1440 + wp["end_min"])) / 60.0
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
        saw_before = True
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


def get_week_ot_plans(week):
  return week.setdefault("overtime_plans", []) if week else []


def get_week_total_ot_hours(week):
  if not week:
    return 0.0
  plans = get_week_ot_plans(week)
  if plans:
    return round(sum(float(p.get("hours", 0.0) or 0.0) for p in plans), 2)
  return round(sum(float(c.get("ot_hours", 0.0) or 0.0) for r in week.get("assignments", {}).values() for c in r), 2)


def get_emp_week_ot_hours(week, emp_id):
  if not week:
    return 0.0
  plans = [p for p in get_week_ot_plans(week) if p.get("emp_id") == emp_id]
  if plans:
    return round(sum(float(p.get("hours", 0.0) or 0.0) for p in plans), 2)
  return round(sum(float(c.get("ot_hours", 0.0) or 0.0) for c in week.get("assignments", {}).get(emp_id, [])), 2)


def apply_overtime_plan_to_week(week, cargo, shift_code, day_idx, hours, mode, emp_id=None, note=""):
  new_week = ensure_week_struct(copy.deepcopy(week))
  hrs = round(max(0.5, float(hours)), 2)
  ot_mins = int(round(hrs * 60))
  parsed_t = parse_raw_cell(shift_code)
  prev_raw, prev_locked, new_raw = None, False, ""
  if emp_id and mode != OT_MODES[3]:
    row = new_week["assignments"].setdefault(emp_id, [parse_raw_cell("") for _ in range(7)])
    cur_c = row[day_idx]
    prev_raw, prev_locked = cur_c.get("raw", ""), bool(cur_c.get("locked", False))
    if mode == OT_MODES[2]:
      if parsed_t["start_min"] is not None:
        s_min = parsed_t["start_min"]
        span = parsed_t["end_min"] - s_min
        e_min = s_min + (ot_mins if ot_mins > span else min(ot_mins, span))
        ext_base = f"{mins_to_hhmm(s_min)}-{mins_to_hhmm(e_min)}"
      else:
        ext_base = shift_code
      new_raw = format_cell_raw(ext_base, ot_hours=hrs)
      row[day_idx] = parse_raw_cell(new_raw, locked=True, ot_hours=hrs)
    else:
      if is_work_shift(cur_c):
        s_min, e_min, is_at, is_cap, cur_ot = cur_c["start_min"], cur_c["end_min"], cur_c.get("is_at", False), cur_c.get("is_cap", False), float(cur_c.get("ot_hours", 0.0) or 0.0)
      elif parsed_t["start_min"] is not None:
        s_min, e_min, is_at, is_cap, cur_ot = parsed_t["start_min"], parsed_t["end_min"], False, False, 0.0
      else:
        s_min, e_min, is_at, is_cap, cur_ot = 480, 960, False, False, 0.0
      if mode == OT_MODES[1]:
        s_min = max(0, s_min - ot_mins)
      else:
        e_min += ot_mins
      total_ot = round(cur_ot + hrs, 2)
      new_raw = format_cell_raw(f"{mins_to_hhmm(s_min)}-{mins_to_hhmm(e_min)}", is_at=is_at, is_cap=is_cap, ot_hours=total_ot)
      row[day_idx] = parse_raw_cell(new_raw, locked=True, ot_hours=total_ot)
  new_week["overtime_plans"].append({
    "id": f"ot_{int(dt.datetime.now().timestamp() * 1000)}_{len(new_week['overtime_plans'])}_{day_idx}",
    "cargo": cargo, "shift_code": shift_code, "day_idx": int(day_idx), "hours": hrs,
    "mode": mode, "emp_id": emp_id if (emp_id and mode != OT_MODES[3]) else None,
    "note": note.strip(), "prev_raw": prev_raw, "prev_locked": prev_locked, "applied_raw": new_raw,
  })
  return new_week


def remove_overtime_plan_from_week(week, plan_id):
  new_week = ensure_week_struct(copy.deepcopy(week))
  target = next((p for p in new_week["overtime_plans"] if p.get("id") == plan_id), None)
  new_week["overtime_plans"] = [p for p in new_week["overtime_plans"] if p.get("id") != plan_id]
  if target and target.get("emp_id") and target.get("prev_raw") is not None:
    eid, d_idx = target["emp_id"], int(target["day_idx"])
    row = new_week["assignments"].get(eid)
    if row and 0 <= d_idx < len(row):
      other = [p for p in new_week["overtime_plans"] if p.get("emp_id") == eid and int(p["day_idx"]) == d_idx]
      if not other:
        row[d_idx] = parse_raw_cell(target["prev_raw"], locked=bool(target.get("prev_locked", False)))
      else:
        cur = row[d_idx]
        rem_h = max(0.0, round(float(cur.get("ot_hours", 0.0) or 0.0) - float(target.get("hours", 0.0) or 0.0), 2))
        row[d_idx] = parse_raw_cell(format_cell_raw(cur["base"], cur.get("is_at", False), cur.get("is_cap", False), rem_h), locked=cur.get("locked", False), ot_hours=rem_h)
  return new_week


def get_shift_coverage_for_day(week, employees, role_configs, cargo, shift_code, day_idx):
  target = get_shift_target_for_day(role_configs.get(cargo, {}), shift_code, day_idx)
  active_emps = [e for e in employees if e["activo"]]
  plans = [p for p in get_week_ot_plans(week) if p.get("cargo") == cargo and p.get("shift_code") == shift_code and int(p.get("day_idx", -1)) == day_idx]
  ot_hours = round(sum(float(p.get("hours", 0.0) or 0.0) for p in plans), 2)
  ot_emp_ids = {p.get("emp_id") for p in plans if p.get("emp_id")}
  if cargo == "Técnico de Operaciones":
    no_at = is_tech_no_at(shift_code)
    assigned = sum(
      1 for e in active_emps
      if covers_shift_window((week["assignments"].get(e["id"], [{}] * 7))[day_idx], shift_code)
      and (e["cargo"] == "Técnico de Operaciones" or e["id"] in ot_emp_ids or (not no_at and (week["assignments"].get(e["id"], [{}] * 7))[day_idx].get("is_at")))
    )
  else:
    assigned = sum(
      1 for e in active_emps if (e["cargo"] == cargo or e["id"] in ot_emp_ids)
      and covers_shift_window((week["assignments"].get(e["id"], [{}] * 7))[day_idx], shift_code)
    )
  return {"target": target, "assigned": assigned, "missing": max(0, target - assigned), "ot_hours": ot_hours, "ot_plans": plans}


def compute_uncovered_tasks(week, employees, role_configs):
  uncovered = []
  for cargo in CARGOS_ORDEN:
    cfg = role_configs.get(cargo)
    if not cfg:
      continue
    for d in range(7):
      for s in get_all_cargo_shifts(cfg):
        cov = get_shift_coverage_for_day(week, employees, role_configs, cargo, s, d)
        if cov["target"] > 0 and cov["missing"] > 0:
          uncovered.append({
            "cargo": cargo, "day_idx": d, "day_name": DAYS_ES[d], "shift_code": s,
            "target": cov["target"], "assigned": cov["assigned"], "missing": cov["missing"], "ot_hours": cov["ot_hours"],
          })
  return uncovered


def get_daily_tech_coverage(week, employees, role_configs):
  tech_cfg = role_configs.get("Técnico de Operaciones", {})
  active_emps = [e for e in employees if e["activo"]]
  results = []
  for d in range(7):
    for s in get_all_cargo_shifts(tech_cfg):
      target, no_at = get_shift_target_for_day(tech_cfg, s, d), is_tech_no_at(s)
      direct_m, at_m = [], []
      for e in active_emps:
        cell = (week["assignments"].get(e["id"], [{}] * 7))[d]
        if not covers_shift_window(cell, s):
          continue
        item = {"id": e["id"], "codigo": e["codigo"], "nombre": e["nombre"], "cargo": e["cargo"], "raw": cell.get("raw", ""), "is_cap": cell.get("is_cap", False)}
        if e["cargo"] == "Técnico de Operaciones":
          item["is_at"] = False
          direct_m.append(item)
        elif not no_at and cell.get("is_at"):
          item["is_at"] = True
          at_m.append(item)
      tot = len(direct_m) + len(at_m)
      results.append({"day_idx": d, "day_name": DAYS_ES[d], "short_day": SHORT_DAYS_ES[d], "shift_code": s, "no_at": no_at, "target": target, "direct_members": direct_m, "at_members": at_m, "total_assigned": tot, "missing": max(0, target - tot)})
  return results


def validate_schedule(week, employees, role_configs, rules, prev_week=None):
  issues = []
  active_emps = [e for e in employees if e["activo"]]
  min_w, max_c = int(rules.get("min_work_between_off", 5)), int(rules.get("max_consecutive", 7))
  for emp in active_emps:
    row = week["assignments"].get(emp["id"], [])
    if len(row) < 7:
      continue
    prev_row = prev_week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)]) if prev_week else []
    prev_sun = prev_row[6] if len(prev_row) == 7 else None
    for d in range(7):
      cur, prev = row[d], (prev_sun if d == 0 else row[d - 1])
      if is_work_shift(cur) and is_work_shift(prev):
        g = get_rest_hours_gap(prev, cur)
        if g is not None and g < rules["min_rest_between"]:
          issues.append({"type": "REST_12H", "emp_id": emp["id"], "day_idx": d, "msg": f"{DAYS_ES[d]}: {emp['nombre']} ({emp['codigo']}): {g}h entre {prev['base']} y {cur['base']} (mín. {rules['min_rest_between']}h)."})
    combined = ([(d - 7, c) for d, c in enumerate(prev_row)] if len(prev_row) == 7 else []) + [(d, c) for d, c in enumerate(row)]
    last_w_idx, streak, saw_prior_break = None, 0, len(prev_row) == 7
    for g_idx, (d_rel, c) in enumerate(combined):
      if is_work_shift(c):
        if last_w_idx is not None and (g_idx - last_w_idx) > 1:
          if all(combined[k][1].get("base") == "L" for k in range(last_w_idx + 1, g_idx)) and d_rel >= 0:
            lw = combined[last_w_idx][1]
            gap_h = round(((g_idx - last_w_idx) * 1440 + c["start_min"] - lw["end_min"]) / 60.0, 1)
            if gap_h < rules["min_rest_off"]:
              issues.append({"type": "REST_DAY_OFF", "emp_id": emp["id"], "day_idx": max(0, d_rel - 1), "msg": f"{DAYS_ES[max(0, d_rel - 1)]}: {emp['nombre']} ({emp['codigo']}): {gap_h}h en Día Libre L (mín. {rules['min_rest_off']}h)."})
        streak += 1
        last_w_idx = g_idx
        if d_rel >= 0 and streak > max_c:
          issues.append({"type": "WORK_STREAK", "emp_id": emp["id"], "day_idx": d_rel, "msg": f"{DAYS_ES[d_rel]}: {emp['nombre']} ({emp['codigo']}): lleva {streak} días seguidos sin descanso L (máx. {max_c})."})
      elif c.get("base") == "L":
        if d_rel >= 0 and saw_prior_break and 0 < streak < min_w and last_w_idx is not None:
          issues.append({"type": "WORK_STREAK", "emp_id": emp["id"], "day_idx": d_rel, "msg": f"{DAYS_ES[d_rel]}: {emp['nombre']} ({emp['codigo']}): solo {streak} días trabajados antes de L (mín. {min_w})."})
        streak, saw_prior_break = 0, True
      else:
        streak, last_w_idx, saw_prior_break = 0, None, True
  for u in compute_uncovered_tasks(week, employees, role_configs):
    if u["cargo"] == "Técnico de Operaciones":
      extra = " (solo Técnico directo, sin AT)." if is_tech_no_at(u["shift_code"]) else "."
      issues.append({"type": "UNCOVERED_TECH", "emp_id": None, "day_idx": u["day_idx"], "msg": f"{u['day_name']}: Faltan {u['missing']} Técnico(s) en {u['shift_code']}{extra}"})
    else:
      issues.append({"type": "UNCOVERED_ROLE", "emp_id": None, "day_idx": u["day_idx"], "msg": f"{u['day_name']}: {u['cargo']} — falta(n) {u['missing']} en {u['shift_code']}."})
  return issues


def auto_assign_at(week, employees, role_configs, rules, prev_week=None):
  new_week = copy.deepcopy(week)
  active_emps = [e for e in employees if e["activo"]]
  for e in active_emps:
    if e["cargo"] == "Técnico de Operaciones":
      continue
    row = new_week["assignments"].get(e["id"], [])
    for d in range(min(7, len(row))):
      if row[d].get("is_at") and not row[d].get("locked"):
        ot_h = row[d].get("ot_hours", 0.0)
        row[d] = parse_raw_cell(format_cell_raw(row[d]["base"], False, row[d].get("is_cap", False), ot_h), ot_hours=ot_h)
  tech_cfg = role_configs.get("Técnico de Operaciones", {})
  candidates = [e for e in active_emps if e["puede_at"] and e["cargo"] in ("Analista de Operaciones", "Auxiliar de Operaciones")]
  avoid_cap = bool(rules.get("avoid_at_on_cap", True))
  assigned_cnt = 0
  for d in range(7):
    for s in get_all_cargo_shifts(tech_cfg):
      target = get_shift_target_for_day(tech_cfg, s, d)
      if is_tech_no_at(s) or target <= 0:
        continue
      covered = sum(1 for e in active_emps if covers_shift_window((new_week["assignments"].get(e["id"], [{}] * 7))[d], s) and (e["cargo"] == "Técnico de Operaciones" or (new_week["assignments"].get(e["id"], [{}] * 7))[d].get("is_at")))
      while covered < target:
        same_cands, flex_cands = [], []
        for e in candidates:
          row = new_week["assignments"].get(e["id"], [])
          if len(row) < 7:
            continue
          c = row[d]
          if c.get("locked") or is_absence_state(c) or c.get("base") == "L" or c.get("is_at"):
            continue
          at_load = sum(1 for x in row if x.get("is_at"))
          cap_pen = 1 if (avoid_cap and c.get("is_cap")) else 0
          role_p = 0 if e["cargo"] == "Auxiliar de Operaciones" else 1
          if covers_shift_window(c, s) or c.get("base") == s:
            same_cands.append((cap_pen, at_load, role_p, e))
          elif is_work_shift(c):
            own_s = c["base"]
            own_t = get_shift_target_for_day(role_configs.get(e["cargo"], {}), own_s, d)
            own_cnt = sum(1 for emp2 in active_emps if emp2["cargo"] == e["cargo"] and covers_shift_window(new_week["assignments"].get(emp2["id"], [{}] * 7)[d], own_s))
            prev_r = prev_week["assignments"].get(e["id"]) if prev_week else None
            if own_cnt > own_t and check_range_fit(row, prev_r, d, d, s, rules) and preserves_rotation_across_off(row, prev_r, d, d, s, rules):
              flex_cands.append((cap_pen, -(own_cnt - own_t), at_load, role_p, e))
        if same_cands:
          same_cands.sort(key=lambda t: (t[0], t[1], t[2]))
          ch = same_cands[0][3]
          cur_c = new_week["assignments"][ch["id"]][d]
          new_week["assignments"][ch["id"]][d] = parse_raw_cell(format_cell_raw(cur_c["base"], True, cur_c.get("is_cap", False), cur_c.get("ot_hours", 0.0)), ot_hours=cur_c.get("ot_hours", 0.0))
          covered += 1
          assigned_cnt += 1
        elif flex_cands:
          flex_cands.sort(key=lambda t: (t[0], t[1], t[2], t[3]))
          ch = flex_cands[0][4]
          cur_c = new_week["assignments"][ch["id"]][d]
          new_week["assignments"][ch["id"]][d] = parse_raw_cell(format_cell_raw(s, True, cur_c.get("is_cap", False), cur_c.get("ot_hours", 0.0)), ot_hours=cur_c.get("ot_hours", 0.0))
          covered += 1
          assigned_cnt += 1
        else:
          break
  return new_week, assigned_cnt


def compute_employee_equity(employees, weeks):
  stats = {}
  for e in employees:
    eid = e["id"]
    wknd, night = 0, 0
    for w in weeks:
      for d, c in enumerate(w.get("assignments", {}).get(eid, [])[:7]):
        if d in (5, 6) and c.get("base") == "L":
          wknd += 1
        if is_work_shift(c) and c.get("start_min", 0) >= 1140:
          night += 1
    stats[eid] = {"wknd_l": wknd, "night_days": night}
  return stats


def generate_next_week(base_week, employees, role_configs, rules, override_start_iso=None, existing_target=None, scheduled_novedades=None, is_same_week_baseline=False, seed_offset=0, history_weeks=None):
  next_start = override_start_iso or add_days_iso(base_week["start_date"], 7)
  next_start_dt, next_end_dt = dt.date.fromisoformat(next_start), dt.date.fromisoformat(next_start) + dt.timedelta(days=6)
  seed_offset = max(0, int(seed_offset or 0))
  equity = compute_employee_equity(employees, history_weeks or [base_week])
  new_week = {
    "id": f"week_{next_start}", "start_date": next_start, "label": week_label_from_monday(next_start),
    "assignments": {}, "overtime_plans": copy.deepcopy(existing_target.get("overtime_plans", [])) if existing_target else [],
  }
  for emp in employees:
    eid = emp["id"]
    if existing_target and eid in existing_target["assignments"]:
      row = [copy.deepcopy(c) if (c.get("locked") or is_absence_state(c)) else parse_raw_cell("") for c in existing_target["assignments"][eid]]
    else:
      row = [parse_raw_cell("") for _ in range(7)]
    for nov in (scheduled_novedades or []):
      if nov["emp_id"] != eid:
        continue
      ns, ne = dt.date.fromisoformat(nov["start_date"]), dt.date.fromisoformat(nov["end_date"])
      if not (ne < next_start_dt or ns > next_end_dt):
        for d in range(7):
          if ns <= next_start_dt + dt.timedelta(days=d) <= ne:
            row[d] = parse_raw_cell(nov["tipo"], locked=True)
    new_week["assignments"][eid] = row

  def get_rotated_shift(cargo, cur_s, step=1):
    pool = get_enabled_pool(role_configs.get(cargo, {}))
    if not pool:
      return cur_s
    if cur_s in pool:
      return pool[(pool.index(cur_s) + step) % len(pool)]
    return next((p for p in pool if p != cur_s), pool[0])

  def count_shift(cargo, day_idx, s_code):
    return sum(1 for emp in employees if emp["activo"] and emp["cargo"] == cargo and len(new_week["assignments"].get(emp["id"], [])) == 7 and covers_shift_window(new_week["assignments"][emp["id"]][day_idx], s_code))

  def count_active_cargo(cargo, day_idx):
    return sum(1 for emp in employees if emp["activo"] and emp["cargo"] == cargo and len(new_week["assignments"].get(emp["id"], [])) == 7 and is_work_shift(new_week["assignments"][emp["id"]][day_idx]))

  def pick_best_shift(cargo, day_indices, prev_row, row, preferred, avoid=None, strict_avoid=False, tie_off=0, emp_id=None):
    cfg = role_configs.get(cargo, {})
    pool = get_enabled_pool(cfg)
    if not pool or not day_indices:
      return preferred

    def fits_all(s):
      sim = copy.deepcopy(row)
      for d in day_indices:
        if sim[d].get("locked") or is_absence_state(sim[d]) or sim[d].get("base") == "L":
          continue
        if not check_range_fit(sim, prev_row, d, d, s, rules):
          return False
        sim[d] = parse_raw_cell(s)
      return True

    cand_pool = [s for s in pool if s != avoid] if (strict_avoid and avoid and any(s != avoid for s in pool)) else pool
    valid = [s for s in cand_pool if fits_all(s)] or [s for s in pool if fits_all(s)] or cand_pool
    rot_s = tie_off % len(valid) if tie_off > 0 else 0
    if rot_s:
      valid = valid[rot_s:] + valid[:rot_s]
    emp_eq = equity.get(emp_id, {})
    best_s, best_sc = valid[0], -10**9
    for s in valid:
      sc = 0
      for d in day_indices:
        t, cur = get_shift_target_for_day(cfg, s, d), count_shift(cargo, d, s)
        if t <= 0:
          sc -= 160
        elif cur < t:
          sc += 260 + (t - cur) * 50 + (450 if cargo == "Técnico de Operaciones" and is_tech_no_at(s) else 0)
        else:
          sc -= 90 * (cur - t + 1)
      if s == preferred:
        sc += 120
      if avoid and s == avoid:
        sc -= 2000 if strict_avoid else 180
      if cargo == "Técnico de Operaciones" and is_tech_no_at(s):
        sc += 25
      if parse_raw_cell(s).get("start_min", 0) >= 1140 and emp_eq.get("night_days", 0) > 10:
        sc -= 12
      if sc > best_sc:
        best_sc, best_s = sc, s
    return best_s

  for cargo in CARGOS_ORDEN:
    cfg = role_configs.get(cargo, {})
    pool = get_enabled_pool(cfg)
    base_emps = [e for e in employees if e["activo"] and e["cargo"] == cargo]
    if not pool or not base_emps:
      continue
    emp_rot = seed_offset % len(base_emps)
    cargo_emps = base_emps[emp_rot:] + base_emps[:emp_rot] if emp_rot else base_emps
    min_w, max_c = rules["min_work_between_off"], rules["max_consecutive"]
    for emp_idx, emp in enumerate(cargo_emps):
      eid = emp["id"]
      base_row = base_week["assignments"].get(eid, [parse_raw_cell("") for _ in range(7)])
      prev_row = None if is_same_week_baseline else base_row
      row = new_week["assignments"][eid]
      if sum(1 for c in row if is_absence_state(c)) >= 5:
        continue
      prev_sun = prev_row[6] if (prev_row and len(prev_row) == 7) else parse_raw_cell("")
      last_wc = next((c for c in reversed(prev_row) if is_work_shift(c)), None) if prev_row else next((c for c in base_row if is_work_shift(c)), None)
      last_w = last_wc["base"] if last_wc else pool[(emp_idx + seed_offset) % len(pool)]
      streak = 0
      if prev_row:
        for c in reversed(prev_row):
          if is_work_shift(c):
            streak += 1
          else:
            break
      off_day = next((i for i, c in enumerate(row) if c.get("locked") and c.get("base") == "L"), None)
      if off_day is None and not any(is_absence_state(c) or c.get("base") == "L" for c in row):
        ex_off = next((i for i, c in enumerate(base_row) if c.get("base") == "L"), -1) if is_same_week_baseline else -1
        if is_same_week_baseline and ex_off != -1 and seed_offset == 0:
          off_day = ex_off
        else:
          base_id = max(0, min(6, max_c - 1 - streak)) if prev_row else ((ex_off + seed_offset) % 7 if ex_off != -1 else (emp_idx + seed_offset) % 7)
          min_a, max_a = (max(0, min_w - streak), min(6, max_c - streak)) if prev_row else (0, 6)
          ideal = min_a + ((base_id - min_a + seed_offset) % max(1, max_a - min_a + 1)) if (prev_row and seed_offset > 0) else base_id
          cands = [d for d in range(min_a, max_a + 1) if not row[d].get("locked") and not is_absence_state(row[d])] or [d for d in range(7) if not row[d].get("locked") and not is_absence_state(row[d])]
          if cands:
            off_day, best_sc = cands[0], -10**9
            wknd_l = equity.get(eid, {}).get("wknd_l", 0)
            for cd in cands:
              day_tgt = get_total_cargo_target_for_day(cfg, cd)
              sc = (-700 if (len(cargo_emps) - 1 < day_tgt or count_active_cargo(cargo, cd) <= day_tgt) else 0)
              sc -= abs(cd - ideal) * 20 + sum(1 for o in cargo_emps if new_week["assignments"][o["id"]][cd].get("base") == "L") * 120
              if cd in (5, 6):
                sc -= wknd_l * 25
              if cd == 5 and day_tgt >= len(cargo_emps):
                sc -= 40
              if is_same_week_baseline and seed_offset > 0 and cd == ex_off:
                sc -= 15
              if sc > best_sc:
                best_sc, off_day = sc, cd
      if off_day is not None and not row[off_day].get("locked"):
        row[off_day] = parse_raw_cell("L")
      if rules["rotate_after_off"] and off_day is not None:
        pre_days = [d for d in range(0, off_day) if not row[d].get("locked") and not is_absence_state(row[d]) and row[d].get("base") != "L"]
        pre_s = last_w
        if pre_days:
          if is_same_week_baseline:
            pref = get_rotated_shift(cargo, last_w, seed_offset) if seed_offset > 0 else (last_w if last_w in pool else pool[0])
            pre_s = pick_best_shift(cargo, pre_days, None, row, pref, None, False, seed_offset, eid)
          elif prev_sun.get("base") == "L":
            pre_s = pick_best_shift(cargo, pre_days, prev_row, row, get_rotated_shift(cargo, last_w, 1 + (seed_offset % max(1, len(pool) - 1))), last_w, True, seed_offset, eid)
          else:
            sun_s = prev_sun["base"] if is_work_shift(prev_sun) else last_w
            sun_need = sum((1 if count_shift(cargo, d, sun_s) < get_shift_target_for_day(cfg, sun_s, d) else -1) for d in pre_days)
            if sun_s in pool and sun_need > 0 and all(check_range_fit(row, prev_row, d, d, sun_s, rules) for d in pre_days):
              pre_s = sun_s
            else:
              pre_s = pick_best_shift(cargo, pre_days, prev_row, row, sun_s, None, False, seed_offset, eid)
          for d in pre_days:
            row[d] = parse_raw_cell(pre_s)
        post_days = [d for d in range(off_day + 1, 7) if not row[d].get("locked") and not is_absence_state(row[d]) and row[d].get("base") != "L"]
        if post_days:
          bb = pre_s if pre_days else last_w
          post_s = pick_best_shift(cargo, post_days, prev_row, row, get_rotated_shift(cargo, bb, 1 + (seed_offset % max(1, len(pool) - 1))), bb, True, seed_offset, eid)
          for d in post_days:
            row[d] = parse_raw_cell(post_s)
      else:
        open_d = [d for d in range(7) if not row[d].get("locked") and not is_absence_state(row[d]) and row[d].get("base") != "L"]
        if open_d:
          ch_s = pick_best_shift(cargo, open_d, prev_row, row, get_rotated_shift(cargo, last_w, 1 if seed_offset == 0 else seed_offset), None, False, seed_offset, eid)
          for d in open_d:
            row[d] = parse_raw_cell(ch_s)

  at_cnt = 0
  if rules.get("auto_assign_at", True):
    new_week, at_cnt = auto_assign_at(new_week, employees, role_configs, rules, prev_week=(None if is_same_week_baseline else base_week))
  return new_week, at_cnt


def trigger_rerotate_active_week(employees, role_configs, rules):
  weeks = st.session_state["weeks"]
  if not weeks:
    return None, 0
  push_undo("Re-rotar semana actual")
  sync_widget_state_to_configs()
  active_idx = min(st.session_state["active_week_idx"], len(weeks) - 1)
  prev_w = weeks[active_idx - 1] if active_idx > 0 else None
  curr_w = weeks[active_idx]
  cur_sig = json.dumps(curr_w["assignments"], sort_keys=True)
  cur_off = int(st.session_state.get("rerotate_offset", 0))
  next_off = cur_off + 1
  for step in range(1, 9):
    cand_w, _ = generate_next_week(
      prev_w or curr_w, employees, role_configs, rules, override_start_iso=curr_w["start_date"],
      existing_target=curr_w, scheduled_novedades=st.session_state["scheduled_novedades"],
      is_same_week_baseline=(prev_w is None), seed_offset=cur_off + step, history_weeks=weeks[:active_idx + 1],
    )
    if json.dumps(cand_w["assignments"], sort_keys=True) != cur_sig:
      next_off = cur_off + step
      break
  st.session_state["rerotate_offset"] = next_off
  st.session_state["preview_draft_sig"] = None
  reg, at_c = generate_next_week(
    prev_w or curr_w, employees, role_configs, rules, override_start_iso=curr_w["start_date"],
    existing_target=curr_w, scheduled_novedades=st.session_state["scheduled_novedades"],
    is_same_week_baseline=(prev_w is None), seed_offset=next_off, history_weeks=weeks[:active_idx + 1],
  )
  st.session_state["weeks"][active_idx] = reg
  return reg, at_c


def analyze_rotation(curr_week, prev_week, employees, role_configs, rules):
  rows = []
  for emp in employees:
    if not emp["activo"]:
      continue
    curr_cells = curr_week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)])
    prev_cells = prev_week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)]) if prev_week else []
    prev_off = next((i for i in range(6, -1, -1) if prev_cells and prev_cells[i].get("base") == "L"), None)
    curr_off = next((i for i, c in enumerate(curr_cells) if c.get("base") == "L"), None)
    combined = (prev_cells + curr_cells) if prev_cells else curr_cells
    days_before_off = None
    if prev_cells and curr_off is not None and prev_off is not None:
      days_before_off = (6 - prev_off) + curr_off
    elif curr_off is not None:
      cnt = 0
      for i in range(curr_off - 1, -1, -1):
        if is_work_shift(curr_cells[i]):
          cnt += 1
        else:
          break
      days_before_off = cnt
    rest_hours = None
    if curr_off is not None:
      goff = (len(prev_cells) + curr_off) if prev_cells else curr_off
      if 0 < goff < len(combined) - 1:
        rest_hours = get_rest_hours_across_day_off(combined[goff - 1], combined[goff + 1])
    max_seq, run = 0, 0
    for c in combined:
      run = (run + 1) if is_work_shift(c) else 0
      max_seq = max(max_seq, run)
    off_ok = True if days_before_off is None else (rules["min_work_between_off"] <= days_before_off <= rules["max_consecutive"])
    rest_ok = True if rest_hours is None else (rest_hours >= rules["min_rest_off"])
    rot_status, rot_detail = "NO_PREV", "Sin semana previa"
    if sum(1 for c in curr_cells if is_absence_state(c)) >= 5:
      rot_status, rot_detail = "ABSENCE", "Novedad (Vacaciones / Suspensión)"
    elif prev_cells:
      prev_last = next((c["base"] for c in reversed(prev_cells) if is_work_shift(c)), None)
      if curr_off is not None:
        b_l = next((curr_cells[i]["base"] for i in range(curr_off - 1, -1, -1) if is_work_shift(curr_cells[i])), prev_last)
        a_l = next((curr_cells[i]["base"] for i in range(curr_off + 1, 7) if is_work_shift(curr_cells[i])), None)
        if b_l and a_l and b_l != a_l:
          rot_status, rot_detail = "ROTATED_AFTER_L", f"Rotó tras L ({DAYS_ES[curr_off]}): {b_l} → {a_l}"
        elif b_l and a_l and b_l == a_l:
          rot_status, rot_detail = "SAME_SHIFT", f"Mantuvo {b_l} tras L ({DAYS_ES[curr_off]})"
        elif prev_last and b_l and prev_last != b_l:
          rot_status, rot_detail = "ROTATED_ON_MONDAY", f"Rotó desde inicio: {prev_last} → {b_l}"
        elif b_l:
          rot_status, rot_detail = "SAME_SHIFT", f"Mantuvo {b_l} (L el domingo)"
      else:
        first_c = next((c["base"] for c in curr_cells if is_work_shift(c)), None)
        if prev_last and first_c and prev_last != first_c:
          rot_status, rot_detail = "ROTATED_ON_MONDAY", f"Rotó desde inicio: {prev_last} → {first_c}"
        elif first_c:
          rot_status, rot_detail = "SAME_SHIFT", f"Mantuvo {first_c}"
    rows.append({"emp": emp, "prev_cells": prev_cells, "curr_cells": curr_cells, "days_before_off": days_before_off, "rest_hours": rest_hours, "max_seq": max_seq, "off_ok": off_ok, "rest_ok": rest_ok, "rot_status": rot_status, "rot_detail": rot_detail})
  return rows


def get_prev_ref_summary(emp_id, prev_week, active_row):
  if not prev_week:
    return ("—", "Primera semana")
  prev_row = prev_week["assignments"].get(emp_id, [parse_raw_cell("") for _ in range(7)])
  prev_sun = prev_row[6] if len(prev_row) == 7 else parse_raw_cell("")
  prev_off = next((i for i in range(6, -1, -1) if prev_row[i].get("base") == "L"), None)
  curr_off = next((i for i, c in enumerate(active_row) if c.get("base") == "L"), None)
  prev_last = next((c["base"] for c in reversed(prev_row) if is_work_shift(c)), None)
  sem_ant = f"Dom: {prev_sun.get('raw') or '—'} | L: {SHORT_DAYS_ES[prev_off] if prev_off is not None else '—'}"
  badge = f"{(6 - prev_off) + curr_off}d→L" if (prev_off is not None and curr_off is not None) else (f"L {SHORT_DAYS_ES[curr_off]}" if curr_off is not None else "Sin L")
  rot_txt = "Novedad" if sum(1 for c in active_row if is_absence_state(c)) >= 5 else "Sin cambios"
  if rot_txt != "Novedad":
    if curr_off is not None:
      b_l = next((active_row[i]["base"] for i in range(curr_off - 1, -1, -1) if is_work_shift(active_row[i])), prev_last)
      a_l = next((active_row[i]["base"] for i in range(curr_off + 1, 7) if is_work_shift(active_row[i])), None)
      if b_l and a_l and b_l != a_l:
        rot_txt = f"Rotó tras L ({SHORT_DAYS_ES[curr_off]}): {b_l} → {a_l}"
      elif prev_last and b_l and prev_last != b_l:
        rot_txt = f"Rotó inicio: {prev_last} → {b_l}"
      elif b_l:
        rot_txt = f"Mantuvo {b_l}"
    else:
      first_c = next((c["base"] for c in active_row if is_work_shift(c)), None)
      if prev_last and first_c and prev_last != first_c:
        rot_txt = f"Rotó inicio: {prev_last} → {first_c}"
      elif first_c:
        rot_txt = f"Mantuvo {first_c}"
  return (sem_ant, f"{badge} · {rot_txt}")


def render_uncovered_tasks_grid(key_prefix, week, employees, role_configs):
  start_dt = dt.date.fromisoformat(week["start_date"])
  c1, c2 = st.columns([1.8, 1.8])
  cargo_f = c1.selectbox("Filtrar cuadrícula por cargo", ["TODOS"] + CARGOS_ORDEN, key=f"{key_prefix}_grid_cargo")
  only_gaps = c2.checkbox("Mostrar solo posiciones con faltantes o Sobretiempo (ST)", value=True, key=f"{key_prefix}_grid_only")
  rows_html, shown = [], 0
  for cargo in CARGOS_ORDEN:
    if cargo_f != "TODOS" and cargo != cargo_f:
      continue
    cfg = role_configs.get(cargo, {})
    ot_en = bool(cfg.get("overtime_enabled", False))
    for shift_code in get_all_cargo_shifts(cfg):
      day_covs = [get_shift_coverage_for_day(week, employees, role_configs, cargo, shift_code, d) for d in range(7)]
      if all(dc["target"] == 0 and dc["ot_hours"] == 0 for dc in day_covs):
        continue
      if only_gaps and not any(dc["missing"] > 0 or dc["ot_hours"] > 0 for dc in day_covs):
        continue
      shown += 1
      no_at_tag = " <span class='pt-badge-part'>Sin AT</span>" if (cargo == "Técnico de Operaciones" and is_tech_no_at(shift_code)) else ""
      ot_tag = " <span class='pt-badge-ot'>ST habilitado</span>" if ot_en else ""
      tds = f"<td class='pt-td' style='font-weight:700;color:#0F172A;'>{esc(cargo)}</td><td class='pt-code'>{esc(shift_code)}{no_at_tag}{ot_tag}</td>"
      for d in range(7):
        dc = day_covs[d]
        tgt, asg, miss, ot_h = dc["target"], dc["assigned"], dc["missing"], dc["ot_hours"]
        if tgt == 0 and ot_h == 0:
          tds += "<td class='pt-gcell' style='background:#F8FAFC;color:#94A3B8;'>—</td>"
          continue
        if miss > 0 and ot_h > 0:
          bg, top_b = "#FEF3C7", f"<span class='pt-badge-part'>Falta {miss} ({asg}/{tgt})</span>"
        elif miss > 0:
          bg, top_b = "#FEF2F2", f"<span class='pt-badge-miss'>Falta {miss} ({asg}/{tgt})</span>"
        else:
          bg, top_b = "#F0FDF4", f"<span class='pt-badge-ok'>✓ {asg}/{tgt}</span>"
        ot_sub = ""
        if ot_h > 0:
          codes = [(next((e["codigo"] for e in employees if e["id"] == p["emp_id"]), p["emp_id"]) if p.get("emp_id") else "Libre") for p in dc["ot_plans"]]
          ot_sub = f"<div><span class='pt-badge-ot'>+{fmt_hours(ot_h)}h ST ({esc(', '.join(codes))})</span></div>"
        tds += f"<td class='pt-gcell' style='background:{bg};'>{top_b}{ot_sub}</td>"
      rows_html.append(f"<tr>{tds}</tr>")
  if shown == 0:
    st.success("¡100% cubierto! No hay tareas sin cubrir ni sobretiempo pendiente con el filtro actual.")
    return
  day_ths = "".join(f"<th class='pt-thd'>{SHORT_DAYS_ES[d]} {(start_dt + dt.timedelta(days=d)).day}-{MONTHS_ES[(start_dt + dt.timedelta(days=d)).month - 1]}</th>" for d in range(7))
  st.markdown(f"<div class='pt-wrap'><table class='pt-tbl'><thead><tr><th class='pt-th'>CARGO</th><th class='pt-th'>POSICIÓN / TURNO</th>{day_ths}</tr></thead><tbody>{''.join(rows_html)}</tbody></table></div>", unsafe_allow_html=True)


def render_overtime_manager(key_prefix, week, active_idx, employees, role_configs):
  plans = get_week_ot_plans(week)
  st.markdown(f"**Programación de Sobretiempo (ST) — Total semana: {fmt_hours(get_week_total_ot_hours(week))}h en {len(plans)} bloque(s)**")
  active_emps = [ensure_employee_struct(e) for e in employees if e["activo"]]
  dir_st_cargos = {c for e in active_emps if e.get("puede_st") for c in e.get("st_cargos", [])}
  f_r1, f_r2 = st.columns([1.8, 1.8])
  only_en = f_r1.checkbox("Solo cargos habilitados para ST (Reglas o Directorio)", value=True, key=f"{key_prefix}_ot_only_en")
  only_dir_st = f_r2.checkbox("Solo personal habilitado para ST en ese cargo (Directorio)", value=True, key=f"{key_prefix}_ot_only_dir")
  avail_cargos = [
    c for c in CARGOS_ORDEN
    if role_configs.get(c, {}).get("overtime_enabled", False) or c in dir_st_cargos
  ] if only_en else list(CARGOS_ORDEN)
  if not avail_cargos:
    st.info("No hay cargos habilitados para Sobretiempo. Habilita ST en el Directorio o en 'Turnos, Reglas y Personal', o desmarca el filtro.")
    return

  o1, o2, o3 = st.columns([1.8, 1.4, 1.2])
  sel_cargo = o1.selectbox("Puesto / Cargo a cubrir con ST", avail_cargos, key=f"{key_prefix}_ot_cargo")
  sel_shift = o2.selectbox("Posición / Turno", get_all_cargo_shifts(role_configs.get(sel_cargo, {})), key=f"{key_prefix}_ot_shift")
  sel_day = o3.selectbox("Día", DAYS_ES, key=f"{key_prefix}_ot_day")

  if only_dir_st:
    cand_emps = [e for e in active_emps if e.get("puede_st") and sel_cargo in e.get("st_cargos", [])]
  else:
    cand_emps = list(active_emps)
  cand_emps = sorted(cand_emps, key=lambda e: (0 if e["cargo"] == sel_cargo else 1, CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
  emp_opts = ["(Sin colaborador — solo bloque ST en posición)"]
  for e in cand_emps:
    used_h = get_emp_week_ot_hours(week, e["id"])
    max_h = float(e.get("st_hours", 8.0) or 0.0)
    st_tag = f"ST máx {fmt_hours(max_h)}h (usadas {fmt_hours(used_h)}h)" if e.get("puede_st") else "ST no habilitado"
    emp_opts.append(f"{e['codigo']} — {e['nombre']} ({e['cargo']} · {st_tag})")
  if only_dir_st and not cand_emps:
    st.warning(f"Ningún colaborador tiene Sobretiempo habilitado para '{sel_cargo}' en el Directorio de Personal. Actívalo en 'Turnos, Reglas y Personal' o desmarca el filtro.")

  o4, o5, o6, o7 = st.columns([2.1, 1.6, 0.9, 1.3])
  sel_emp_lbl = o4.selectbox("Colaborador asignado", emp_opts, key=f"{key_prefix}_ot_emp")
  chosen_emp = cand_emps[emp_opts.index(sel_emp_lbl) - 1] if sel_emp_lbl != emp_opts[0] else None
  sel_mode = o5.selectbox("Modalidad de aplicación", OT_MODES, key=f"{key_prefix}_ot_mode")
  def_hrs = float(role_configs.get(sel_cargo, {}).get("overtime_default_hours", 4.0))
  if chosen_emp:
    rem_h = max(0.5, round(float(chosen_emp.get("st_hours", 8.0) or 8.0) - get_emp_week_ot_hours(week, chosen_emp["id"]), 2))
    def_hrs = min(24.0, rem_h)
  emp_tag = chosen_emp["id"] if chosen_emp else "none"
  hrs_key = f"{key_prefix}_ot_hrs_{emp_tag}_{sel_cargo}"
  sel_hrs = float(o6.number_input("Horas ST", 0.5, 24.0, value=def_hrs, step=0.5, key=hrs_key))
  ot_note = o7.text_input("Observación (opcional)", placeholder="Ej. Apoyo operativo", key=f"{key_prefix}_ot_note")

  if chosen_emp:
    new_tot = get_emp_week_ot_hours(week, chosen_emp["id"]) + sel_hrs
    lim_h = float(chosen_emp.get("st_hours", 8.0) or 0.0)
    if chosen_emp.get("puede_st") and new_tot > lim_h:
      st.caption(f"⚠️ Con este bloque, {chosen_emp['nombre']} sumará {fmt_hours(new_tot)}h ST (tope en directorio: {fmt_hours(lim_h)}h).")

  if st.button("➕ Agregar Sobretiempo (ST)", type="primary", key=f"{key_prefix}_ot_add_btn"):
    push_undo("Agregar Sobretiempo")
    chosen_id = chosen_emp["id"] if chosen_emp else None
    st.session_state["weeks"][active_idx] = apply_overtime_plan_to_week(week, sel_cargo, sel_shift, DAYS_ES.index(sel_day), sel_hrs, sel_mode, chosen_id, ot_note)
    st.success(f"Sobretiempo de +{fmt_hours(sel_hrs)}h agregado en {sel_day} ({sel_cargo} · {sel_shift}).")
    st.rerun()

  for p in plans:
    emp_o = next((e for e in employees if e["id"] == p.get("emp_id")), None)
    who = f"{emp_o['codigo']} {emp_o['nombre']}" if emp_o else "Sin colaborador asignado"
    note_s = f" · {p['note']}" if p.get("note") else ""
    pc1, pc2 = st.columns([5.2, 0.8])
    pc1.markdown(
      f"<div style='padding:6px 10px;border-radius:6px;background:#F5F3FF;color:#4C1D95;border:1px solid #C4B5FD;font-size:12px;'>"
      f"<strong>{esc(DAYS_ES[p['day_idx']])}</strong> · <strong>{esc(p['cargo'])}</strong> ({esc(p['shift_code'])}) · "
      f"<strong>+{fmt_hours(p['hours'])}h ST</strong> · {esc(who)} · <em>{esc(p['mode'])}</em>{esc(note_s)}</div>",
      unsafe_allow_html=True,
    )
    if pc2.button("Quitar", key=f"{key_prefix}_ot_del_{p['id']}", use_container_width=True):
      push_undo("Quitar Sobretiempo")
      st.session_state["weeks"][active_idx] = remove_overtime_plan_from_week(week, p["id"])
      st.rerun()


def export_week_to_excel_bytes(week, employees, role_configs=None):
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = "Horario Semanal"
  start_dt = dt.date.fromisoformat(week["start_date"])
  ws.append(["CODIGO", "NOMBRE", "CARGO", "HRS ST"] + [f"{DAYS_ES[i]} {(start_dt + dt.timedelta(days=i)).day}-{(start_dt + dt.timedelta(days=i)).month:02d}" for i in range(7)])
  thin = Side(border_style="thin", color="CBD5E1")
  border = Border(left=thin, right=thin, top=thin, bottom=thin)
  for ci in range(1, 12):
    c = ws.cell(row=1, column=ci)
    c.font, c.fill, c.alignment, c.border = Font(bold=True, color="0F172A", size=10), PatternFill("solid", fgColor="E2E8F0"), Alignment(horizontal="center", vertical="center"), border
  ws.row_dimensions[1].height = 24
  sorted_emps = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
  for r_idx, emp in enumerate(sorted_emps, start=2):
    rcells = week["assignments"].get(emp["id"], [parse_raw_cell("") for _ in range(7)])
    eot = get_emp_week_ot_hours(week, emp["id"])
    vals = [emp["codigo"], emp["nombre"], emp["cargo"], f"{fmt_hours(eot)}h" if eot > 0 else "—"] + [c.get("raw", "") for c in rcells]
    for ci, val in enumerate(vals, start=1):
      cell = ws.cell(row=r_idx, column=ci, value=val)
      cell.border = border
      if ci <= 4:
        cell.alignment = Alignment(horizontal="center" if ci in (1, 4) else "left", vertical="center")
        cell.font = Font(size=10, color="5B21B6" if (ci == 4 and eot > 0) else "0F172A", bold=(ci == 4 and eot > 0))
      else:
        bg, fg, _ = get_cell_colors(rcells[ci - 5])
        cell.fill, cell.font, cell.alignment = PatternFill("solid", fgColor=bg.lstrip("#")), Font(size=10, bold=True, color=fg.lstrip("#")), Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r_idx].height = 22
  if role_configs:
    f_row = len(sorted_emps) + 3
    ws.cell(row=f_row, column=1, value="RESUMEN COBERTURA DIARIA").font = Font(bold=True, size=10, color="0F172A")
    for cargo in CARGOS_ORDEN:
      for s in get_all_cargo_shifts(role_configs.get(cargo, {})):
        covs = [get_shift_coverage_for_day(week, employees, role_configs, cargo, s, d) for d in range(7)]
        if all(cv["target"] == 0 and cv["ot_hours"] == 0 for cv in covs):
          continue
        f_row += 1
        ws.cell(row=f_row, column=2, value=cargo).border = border
        ws.cell(row=f_row, column=3, value=s).border = border
        ts = sum(cv["ot_hours"] for cv in covs)
        ws.cell(row=f_row, column=4, value=f"+{fmt_hours(ts)}h" if ts > 0 else "—").border = border
        for d, cv in enumerate(covs):
          txt = f"{cv['assigned']}/{cv['target']}" + (f" (-{cv['missing']})" if cv["missing"] > 0 else "") + (f" +{fmt_hours(cv['ot_hours'])}h ST" if cv["ot_hours"] > 0 else "")
          c = ws.cell(row=f_row, column=5 + d, value=txt)
          c.border, c.alignment = border, Alignment(horizontal="center", vertical="center")
          if cv["missing"] > 0:
            c.fill, c.font = PatternFill("solid", fgColor="FEE2E2"), Font(size=9, bold=True, color="991B1B")
  for idx, w in enumerate([10, 24, 26, 10] + [19] * 7, start=1):
    ws.column_dimensions[get_column_letter(idx)].width = w
  ws_st = wb.create_sheet("Sobretiempo (ST)")
  ws_st.append(["DÍA", "CARGO", "POSICIÓN", "HORAS ST", "COLABORADOR", "MODALIDAD", "OBSERVACIÓN"])
  for ci in range(1, 8):
    c = ws_st.cell(row=1, column=ci)
    c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF", size=10), PatternFill("solid", fgColor="5B21B6"), Alignment(horizontal="center", vertical="center")
  for p in get_week_ot_plans(week):
    emp_o = next((e for e in employees if e["id"] == p.get("emp_id")), None)
    ws_st.append([DAYS_ES[p["day_idx"]], p["cargo"], p["shift_code"], p["hours"], f"{emp_o['codigo']} - {emp_o['nombre']}" if emp_o else "Sin colaborador", p["mode"], p.get("note", "")])
  for idx, w in enumerate([14, 25, 16, 12, 28, 34, 24], start=1):
    ws_st.column_dimensions[get_column_letter(idx)].width = w
  bio = io.BytesIO()
  wb.save(bio)
  bio.seek(0)
  return bio.getvalue()


def parse_dataframe_to_roster(df, start_iso, existing_employees=None):
  cols = {strip_accents(str(c)).upper().strip(): c for c in df.columns}
  col_cod = next((v for k, v in cols.items() if "COD" in k), None)
  col_nom = next((v for k, v in cols.items() if "NOMB" in k), None)
  col_car = next((v for k, v in cols.items() if "CARGO" in k or "PUESTO" in k), None)
  day_cols = []
  for i, d_es in enumerate(DAYS_ES):
    d_norm = strip_accents(d_es)
    match = next((v for k, v in cols.items() if d_norm in k or d_norm[:3] in k), None)
    if not match and len(df.columns) >= 10:
      off = 4 if any("ST" in k for k in cols) and len(df.columns) >= 11 else 3
      if off + i < len(df.columns):
        match = df.columns[off + i]
    day_cols.append(match)
  if not col_nom or len([c for c in day_cols if c is not None]) < 7:
    raise ValueError("El archivo o texto debe incluir columnas CODIGO, NOMBRE, CARGO y los 7 días (LUNES a DOMINGO).")
  prev_map = {e["id"]: e for e in (existing_employees or [])}
  new_emps, assignments = [], {}
  for idx, row in df.iterrows():
    nombre = str(row.get(col_nom, "") or "").strip()
    if not nombre or nombre.lower() == "nan" or nombre.upper() == "RESUMEN COBERTURA DIARIA":
      continue
    codigo = str(row.get(col_cod, "") or "").strip() if col_cod else str(idx + 1)
    codigo = codigo[:-2] if codigo.endswith(".0") else codigo
    cargo_raw = str(row.get(col_car, "") or "Auxiliar de Operaciones").strip() if col_car else "Auxiliar de Operaciones"
    cargo = next((c for c in CARGOS_ORDEN if strip_accents(c).lower() == strip_accents(cargo_raw).lower()), "Auxiliar de Operaciones")
    cells = [parse_raw_cell("" if pd.isna(row.get(dc)) else str(row.get(dc))) for dc in day_cols]
    eid = codigo or f"emp_{idx}"
    pe = prev_map.get(eid, {})
    new_emps.append({
      "id": eid, "codigo": codigo, "nombre": nombre, "cargo": cargo,
      "puede_at": pe.get("puede_at", any(c.get("is_at") for c in cells) or cargo in ("Analista de Operaciones", "Auxiliar de Operaciones")),
      "activo": pe.get("activo", True),
      "puede_st": bool(pe.get("puede_st", False)),
      "st_hours": float(pe.get("st_hours", 8.0) or 8.0),
      "st_cargos": list(pe.get("st_cargos", [cargo])) or [cargo],
    })
    assignments[eid] = cells
  if not new_emps:
    raise ValueError("No se encontraron filas válidas de colaboradores.")
  return new_emps, {"id": f"week_{start_iso}", "start_date": start_iso, "label": week_label_from_monday(start_iso), "assignments": assignments, "overtime_plans": []}


def parse_pasted_text_to_roster(text, start_iso, existing_employees=None):
  lines = [ln for ln in text.splitlines() if ln.strip()]
  if len(lines) < 2:
    raise ValueError("Pega la fila de encabezados (CODIGO, NOMBRE, CARGO, LUNES...DOMINGO) y al menos un colaborador.")
  sep = "\t" if "\t" in lines[0] else (";" if lines[0].count(";") >= 5 else ",")
  rows = [[cell.strip() for cell in ln.split(sep)] for ln in lines]
  ml = max(len(r) for r in rows)
  return parse_dataframe_to_roster(pd.DataFrame([r + [""] * (ml - len(r)) for r in rows[1:]], columns=rows[0]), start_iso, existing_employees)


def render_novedad_form(key_prefix, employees, default_start_str, allow_rerotate=True, active_week_exists=True):
  emps_s = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
  if not emps_s:
    st.info("No hay colaboradores activos disponibles.")
    return
  emp_labels = [f"{e['codigo']} — {e['nombre']} ({e['cargo']})" for e in emps_s]
  def_mon = dt.date.fromisoformat(default_start_str)
  k1, k2 = f"{key_prefix}_d1", f"{key_prefix}_d2"
  st.session_state.setdefault(k1, def_mon)
  st.session_state.setdefault(k2, def_mon + dt.timedelta(days=4))
  for col, lbl, off_a, off_b, pk in zip(st.columns(4), ["Solo 1 día", "Lun–Vie (5 días)", "Sáb–Dom", "Toda la semana"], [0, 0, 5, 0], [0, 4, 6, 6], ["p1", "p2", "p3", "p4"]):
    if col.button(lbl, key=f"{key_prefix}_{pk}", use_container_width=True):
      st.session_state[k1], st.session_state[k2] = def_mon + dt.timedelta(days=off_a), def_mon + dt.timedelta(days=off_b)
      st.rerun()
  c1, c2, c3, c4 = st.columns([2.2, 1.2, 1.1, 1.1])
  sel_e = c1.selectbox("Colaborador", emp_labels, key=f"{key_prefix}_emp")
  sel_t = c2.selectbox("Tipo de novedad", NOVEDAD_OPTIONS, key=f"{key_prefix}_tipo")
  d1, d2 = c3.date_input("Desde", key=k1), c4.date_input("Hasta", key=k2)
  o1, o2, o3 = st.columns([1.4, 1.4, 1.4])
  save_f = o1.checkbox("Guardar para futuras semanas", value=True, key=f"{key_prefix}_save")
  apply_n = o2.checkbox("Aplicar en semanas ya creadas", value=active_week_exists, disabled=not active_week_exists, key=f"{key_prefix}_apply")
  rerot = o3.checkbox("Re-rotar semana activa", value=False, disabled=not active_week_exists, key=f"{key_prefix}_rerot") if allow_rerotate else False
  if st.button("Guardar Novedad", type="primary", key=f"{key_prefix}_submit"):
    emp = emps_s[emp_labels.index(sel_e)]
    s_iso, e_iso = min(d1, d2).strftime("%Y-%m-%d"), max(d1, d2).strftime("%Y-%m-%d")
    nov = {"id": f"nov_{emp['id']}_{dt.datetime.now().timestamp()}", "emp_id": emp["id"], "tipo": sel_t, "start_date": s_iso, "end_date": e_iso}
    if save_f:
      st.session_state["scheduled_novedades"].append(nov)
    applied = 0
    if apply_n and st.session_state["weeks"]:
      push_undo(f"Novedad {sel_t}")
      nw_list = []
      for w in st.session_state["weeks"]:
        nw, cnt = apply_novedad_to_week(w, nov)
        applied += cnt
        nw_list.append(nw)
      st.session_state["weeks"] = nw_list
    if rerot and st.session_state["weeks"]:
      trigger_rerotate_active_week(st.session_state["employees"], st.session_state["role_configs"], st.session_state["rules"])
    st.success(f"Novedad {sel_t} registrada para {emp['nombre']} ({s_iso} al {e_iso}). Días aplicados: {applied}.")
    st.rerun()


def render_no_active_week_reminder(section_title):
  st.markdown(
    "<div style='background:#FFFFFF;border:1px solid #CBD5E1;border-left:5px solid #0369A1;border-radius:10px;padding:22px 24px;margin:12px 0;max-width:860px;'>"
    "<div style='display:inline-block;background:#E0F2FE;color:#075985;border:1px solid #BAE6FD;border-radius:6px;padding:3px 9px;font-size:11px;font-weight:700;text-transform:uppercase;margin-bottom:10px;'>Paso inicial requerido</div>"
    "<h3 style='margin:0 0 8px 0;color:#0F172A;font-size:20px;'>No hay ninguna semana activa cargada todavía</h3>"
    f"<p style='margin:0;color:#475569;font-size:14px;'>Para usar <strong>{esc(section_title)}</strong>, primero carga tu programación base en <strong>Importar / Exportar Excel</strong>.</p></div>",
    unsafe_allow_html=True,
  )


def render_inline_week_cell_editor(key_prefix, target_week, employees, role_configs, is_preview_draft=False):
  emps_s = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
  if not emps_s:
    st.info("No hay colaboradores activos.")
    return
  e_labels = [f"{e['codigo']} — {e['nombre']} ({e['cargo']})" for e in emps_s]
  ed1, ed2, ed3 = st.columns([2.2, 1.1, 1.1])
  sel_e = ed1.selectbox("Colaborador", e_labels, key=f"{key_prefix}_emp")
  d_from, d_to = ed2.selectbox("Desde día", DAYS_ES, index=0, key=f"{key_prefix}_d1"), ed3.selectbox("Hasta día", DAYS_ES, index=0, key=f"{key_prefix}_d2")
  emp_obj = emps_s[e_labels.index(sel_e)]
  d1, d2 = DAYS_ES.index(d_from), max(DAYS_ES.index(d_from), DAYS_ES.index(d_to))
  cur_c = target_week["assignments"].get(emp_obj["id"], [parse_raw_cell("") for _ in range(7)])[d1]
  presets = ["(Escribir manual)"] + role_configs.get(emp_obj["cargo"], {}).get("rotation_pool", []) + list(SPECIAL_STATES)
  ed4, ed5, ed6, ed7, ed8 = st.columns([1.6, 1.6, 0.9, 0.8, 0.9])
  sel_p = ed4.selectbox("Turno o novedad rápida", presets, key=f"{key_prefix}_preset")
  m_val = ed5.text_input("Valor de celda", value=(cur_c.get("raw", "") if sel_p == "(Escribir manual)" else sel_p), key=f"{key_prefix}_val_{emp_obj['id']}_{d1}_{sel_p}")
  ot_val = float(ed6.number_input("ST (h)", 0.0, 24.0, value=float(cur_c.get("ot_hours", 0.0) or 0.0), step=0.5, key=f"{key_prefix}_ot_{emp_obj['id']}_{d1}"))
  chk_at = ed7.checkbox("AT", value=cur_c.get("is_at", False), key=f"{key_prefix}_at")
  chk_lock = ed8.checkbox("Fijar", value=cur_c.get("locked", False), key=f"{key_prefix}_lock")
  save_fut = st.checkbox("Guardar también en Novedades programadas si es novedad", value=True, key=f"{key_prefix}_save_nov")
  if st.button("Guardar cambio en rango seleccionado", type="primary", key=f"{key_prefix}_save_btn"):
    if not is_preview_draft:
      push_undo("Edición manual")
    bc = m_val.strip()
    if bc.upper() in SPECIAL_STATES:
      final_raw, final_lock, final_ot = bc.upper(), True, 0.0
    else:
      pm = parse_raw_cell(bc)
      final_ot = ot_val if ot_val > 0 else float(pm.get("ot_hours", 0.0) or 0.0)
      final_raw, final_lock = format_cell_raw(pm["base"], chk_at, pm["is_cap"], final_ot), chk_lock
    row = target_week["assignments"].setdefault(emp_obj["id"], [parse_raw_cell("") for _ in range(7)])
    for dd in range(d1, d2 + 1):
      row[dd] = parse_raw_cell(final_raw, locked=final_lock, ot_hours=final_ot)
    if save_fut and bc.upper() in SPECIAL_STATES:
      st.session_state["scheduled_novedades"].append({"id": f"nov_{emp_obj['id']}_{dt.datetime.now().timestamp()}", "emp_id": emp_obj["id"], "tipo": bc.upper(), "start_date": add_days_iso(target_week["start_date"], d1), "end_date": add_days_iso(target_week["start_date"], d2)})
    if is_preview_draft:
      st.session_state["preview_dirty"] = True
    st.success(f"Actualizado {emp_obj['nombre']} de {DAYS_ES[d1]} a {DAYS_ES[d2]}.")
    st.rerun()


# ----------------- INICIO DE APP -----------------
init_state()
sync_widget_state_to_configs()
st.markdown(TABLE_CSS, unsafe_allow_html=True)
st.title("Planificador de Turnos Operativos")
st.caption("Rotación semanal tras descansos · Descansos 12h / 24h · Cuadrícula de tareas pendientes · Gestión de Sobretiempo (ST) y personal")

weeks, employees, role_configs, rules = st.session_state["weeks"], st.session_state["employees"], st.session_state["role_configs"], st.session_state["rules"]
has_weeks = len(weeks) > 0
if has_weeks:
  st.session_state["active_week_idx"] = min(st.session_state["active_week_idx"], len(weeks) - 1)
  active_idx = st.session_state["active_week_idx"]
  active_week = ensure_week_struct(weeks[active_idx])
  prev_week = ensure_week_struct(weeks[active_idx - 1]) if active_idx > 0 else None
else:
  active_idx, active_week, prev_week = 0, None, None

top1, top2, top3, top4, top5 = st.columns([2.8, 0.9, 1.0, 1.7, 1.6])
with top1:
  if has_weeks:
    wlbls = [f"{i + 1}. {w['label']}" for i, w in enumerate(weeks)]
    c_idx = wlbls.index(st.selectbox("Semana activa", wlbls, index=active_idx))
    if c_idx != active_idx:
      st.session_state["active_week_idx"] = c_idx
      st.rerun()
  else:
    st.selectbox("Semana activa", ["— Sin semana activa cargada —"], index=0, disabled=True)
with top2:
  st.write(""); st.write("")
  ucnt = len(st.session_state.get("undo_stack", []))
  if st.button(f"↩ Deshacer ({ucnt})" if ucnt else "↩ Deshacer", disabled=(ucnt == 0), use_container_width=True):
    if pop_undo():
      st.rerun()
with top3:
  st.write(""); st.write("")
  if st.button("Eliminar", disabled=not has_weeks, use_container_width=True):
    push_undo("Eliminar semana")
    st.session_state["weeks"].pop(active_idx)
    st.session_state["active_week_idx"] = max(0, active_idx - 1)
    st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"] = False
    st.rerun()
with top4:
  st.write(""); st.write("")
  if st.button("Generar Siguiente Semana", type="primary", disabled=not has_weeks, use_container_width=True):
    nw, at_c = generate_next_week(weeks[-1], employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], history_weeks=weeks)
    st.session_state["weeks"].append(nw)
    st.session_state["active_week_idx"] = len(st.session_state["weeks"]) - 1
    st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"], st.session_state["preview_seed_offset"] = False, 0
    st.success(f"Semana '{nw['label']}' generada ({at_c} turno(s) AT asignados).")
    st.rerun()
with top5:
  st.write(""); st.write("")
  if has_weeks:
    st.download_button("Descargar Excel (.xlsx)", data=export_week_to_excel_bytes(active_week, employees, role_configs), file_name=f"Horario_{active_week['start_date']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
  else:
    st.button("Descargar Excel (.xlsx)", disabled=True, use_container_width=True)

if has_weeks:
  issues = validate_schedule(active_week, employees, role_configs, rules, prev_week)
  uncovered = compute_uncovered_tasks(active_week, employees, role_configs)
  active_emps_cnt = sum(1 for e in employees if e["activo"])
  nov_cnt = sum(1 for e in employees if e["activo"] and any(is_absence_state(c) for c in active_week["assignments"].get(e["id"], [])))
  at_cnt = sum(sum(1 for c in active_week["assignments"].get(e["id"], []) if c.get("is_at")) for e in employees if e["activo"])
  rule_issues = [i for i in issues if i["type"] in ("REST_12H", "REST_DAY_OFF", "WORK_STREAK")]
  tech_gaps = sum(u["missing"] for u in uncovered if u["cargo"] == "Técnico de Operaciones")
  uncovered_total = sum(u["missing"] for u in uncovered)
  ot_total_h = get_week_total_ot_hours(active_week)
  m1, m2, m3, m4, m5, m6, m7 = st.columns(7)
  m1.metric("Activos", active_emps_cnt); m2.metric("Novedades", nov_cnt); m3.metric("Turnos AT", at_cnt)
  m4.metric("Descansos / Rachas", "OK" if not rule_issues else f"{len(rule_issues)} alertas")
  m5.metric("Técnicos", "100% cubierto" if tech_gaps == 0 else f"{tech_gaps} faltante(s)")
  m6.metric("Tareas sin cubrir", uncovered_total); m7.metric("Sobretiempo (ST)", f"{fmt_hours(ot_total_h)}h")
else:
  issues, uncovered, rule_issues, uncovered_total, ot_total_h = [], [], [], 0, 0.0
  st.info("Sin semana activa: abre la pestaña **Importar / Exportar Excel** para subir tu programación o pegarla desde Excel.")

tab1, tab2, tab3, tab4, tab5 = st.tabs(["Horario Semanal", "Rotación y Descansos", "Cobertura y Apoyo AT", "Turnos, Reglas y Personal", "Importar / Exportar Excel"])

with tab1:
  if not has_weeks:
    render_no_active_week_reminder("Horario Semanal")
  else:
    f1, f2, f3, f4, f5 = st.columns([2, 1.5, 1.2, 1.4, 1.4])
    search_q = f1.text_input("Buscar código o nombre", placeholder="Ej. 671 o Guardao")
    cargo_sel = f2.selectbox("Filtrar por cargo", ["TODOS"] + CARGOS_ORDEN, key="t1_cargo")
    only_alerts = f3.checkbox(f"Solo alertas ({len(rule_issues)})", key="t1_alerts")
    show_prev_ref = f4.checkbox("Ver ref. semana anterior", value=True, key="t1_prev")
    if f5.button("Auto-cubrir Técnicos (AT)", use_container_width=True):
      push_undo("Auto-cubrir AT")
      nw, cnt = auto_assign_at(active_week, employees, role_configs, rules, prev_week)
      st.session_state["weeks"][active_idx] = nw
      st.success(f"Se asignaron {cnt} turno(s) AT automáticamente.")
      st.rerun()

    legend_items = [("#70AD47","#558733","Mañana (03:00)"),("#B6C3B4","#92A390","Mañana (06:00)"),("#CC9900","#9E7600","Tarde (11:00)"),("#C850B0","#9E3889","Apoyo AT / 13:00"),("#8E9FB4","#6C7F96","Noche (19:00)"),("#25A9D8","#1885AD","Líder / 20:00"),("#B6BE5F","#8E9640","Trasnoche (23:00)"),("#C6B39A","#A89378","L (Libre)"),("#DDD6FE","#8B5CF6","Sobretiempo (ST)")]
    st.markdown("<div style='margin:4px 0 8px 0;display:flex;flex-wrap:wrap;align-items:center;'>" + "".join(f"<span style='display:inline-flex;align-items:center;gap:5px;font-size:11px;color:#475569;margin-right:12px;'><span style='display:inline-block;width:13px;height:13px;border-radius:3px;background:{bg};border:1px solid {brd};'></span>{lbl}</span>" for bg, brd, lbl in legend_items) + "</div>", unsafe_allow_html=True)

    start_dt = dt.date.fromisoformat(active_week["start_date"])
    day_headers = []
    for i in range(7):
      d_obj = start_dt + dt.timedelta(days=i)
      at_d = sum(1 for e in employees if e["activo"] and (active_week["assignments"].get(e["id"], [{}] * 7))[i].get("is_at"))
      ot_d = sum(float(p.get("hours", 0.0) or 0.0) for p in get_week_ot_plans(active_week) if int(p.get("day_idx", -1)) == i)
      subs = ([f"<span style='color:#9E3889;'>{at_d} AT</span>"] if at_d > 0 else []) + ([f"<span style='color:#5B21B6;'>+{fmt_hours(ot_d)}h ST</span>"] if ot_d > 0 else [])
      day_headers.append(f"<div>{SHORT_DAYS_ES[i]} {d_obj.day}-{MONTHS_ES[d_obj.month - 1]}</div>" + (f"<div style='font-size:10px;font-weight:700;'>{' · '.join(subs)}</div>" if subs else ""))

    issue_eids = {i["emp_id"] for i in rule_issues if i["emp_id"]}
    filt_emps = sorted([e for e in employees if e["activo"]], key=lambda e: (CARGOS_ORDEN.index(e["cargo"]) if e["cargo"] in CARGOS_ORDEN else 99, e["nombre"]))
    if cargo_sel != "TODOS":
      filt_emps = [e for e in filt_emps if e["cargo"] == cargo_sel]
    if search_q.strip():
      q = search_q.strip().lower()
      filt_emps = [e for e in filt_emps if q in e["nombre"].lower() or q in e["codigo"].lower()]
    if only_alerts:
      filt_emps = [e for e in filt_emps if e["id"] in issue_eids]

    th_cells = "<th class='pt-th'>CODIGO</th><th class='pt-th'>NOMBRE</th><th class='pt-th'>CARGO</th><th class='pt-th'>HRS ST</th>" + ("<th class='pt-th'>SEM ANT (Dom / L)</th><th class='pt-th'>DÍAS P/ L Y ROT.</th>" if show_prev_ref else "") + "".join(f"<th class='pt-thd'>{dh}</th>" for dh in day_headers)
    rows_html = []
    for e in filt_emps:
      r = active_week["assignments"].get(e["id"], [parse_raw_cell("") for _ in range(7)])
      at_b = " <span style='color:#9E3889;font-size:10px;font-weight:700;'>· AT</span>" if e["puede_at"] else ""
      eot = get_emp_week_ot_hours(active_week, e["id"])
      ot_col = f"<span style='color:#5B21B6;font-weight:800;'>+{fmt_hours(eot)}h</span>" if eot > 0 else "<span style='color:#94A3B8;'>—</span>"
      tds = f"<td class='pt-code'>{esc(e['codigo'])}</td><td class='pt-td' style='font-weight:600;'>{esc(e['nombre'])}{at_b}</td><td class='pt-td' style='color:#475569;'>{esc(e['cargo'])}</td><td class='pt-td' style='text-align:center;'>{ot_col}</td>"
      if show_prev_ref:
        sa, rt = get_prev_ref_summary(e["id"], prev_week, r)
        tds += f"<td class='pt-ref' style='color:#475569;'>{esc(sa)}</td><td class='pt-ref' style='color:#0F172A;'>{esc(rt)}</td>"
      for di in range(7):
        c = r[di]
        bg, fg, _ = get_cell_colors(c)
        err = any(i["emp_id"] == e["id"] and i["day_idx"] == di for i in rule_issues)
        cot = float(c.get("ot_hours", 0.0) or 0.0)
        st_sub = f"<div><span class='pt-st-sub'>ST +{fmt_hours(cot)}h</span></div>" if cot > 0 else ""
        tds += f"<td class='pt-cell' style='border:{'2px solid #DC2626' if err else '1px solid #CBD5E1'};background:{bg};color:{fg};'>{esc(c.get('raw') or '—')}{' 🔒' if c.get('locked') else ''}{st_sub}</td>"
      rows_html.append(f"<tr>{tds}</tr>")
    st.markdown(f"<div class='pt-wrap'><table class='pt-tbl'><thead><tr>{th_cells}</tr></thead><tbody>{''.join(rows_html)}</tbody></table></div>", unsafe_allow_html=True)

    b1, b2 = st.columns([3, 1.4])
    b1.caption(f"Mostrando {len(filt_emps)} de {active_emps_cnt} colaboradores activos.")
    if b2.button("Re-rotar semana actual", key="t1_rerotate_btn", use_container_width=True):
      reg, at_c = trigger_rerotate_active_week(employees, role_configs, rules)
      if reg:
        st.success(f"Semana '{reg['label']}' re-rotada ({at_c} turno(s) AT asignados).")
        st.rerun()

    st.divider()
    st.subheader(f"Cuadrícula de Tareas Sin Cubrir y Sobretiempo ({uncovered_total} vacante(s) · {fmt_hours(ot_total_h)}h ST)")
    render_uncovered_tasks_grid("t1", active_week, employees, role_configs)
    with st.expander("⏱️ Programar Sobretiempo (ST) por posición y cantidad de horas", expanded=(uncovered_total > 0 or ot_total_h > 0)):
      render_overtime_manager("t1", active_week, active_idx, employees, role_configs)
    with st.expander("➕ Agregar novedad por rango (Vacaciones, Suspensión, Libre, Incapacidad, Permiso)"):
      render_novedad_form("t1_nov", employees, active_week["start_date"], allow_rerotate=True, active_week_exists=True)
    with st.expander("✏️ Editar turno, Sobretiempo (ST) o novedad puntual de un colaborador"):
      render_inline_week_cell_editor("t1_ed", active_week, employees, role_configs, is_preview_draft=False)
    if rule_issues:
      st.subheader(f"Alertas de Descanso y Rachas ({len(rule_issues)})")
      for iss in rule_issues:
        st.warning(iss["msg"])

with tab2:
  if not has_weeks:
    render_no_active_week_reminder("Rotación y Descansos")
  else:
    st.subheader("Análisis de Días para Descanso (L) y Rotación Tras Días Libres")
    base_ref = weeks[-1]
    base_sig = json.dumps({"base": base_ref["assignments"], "d": base_ref["start_date"], "e": [(e["id"], e["cargo"], e["activo"], e["puede_at"]) for e in employees], "c": role_configs, "r": rules, "n": st.session_state["scheduled_novedades"], "o": st.session_state["preview_seed_offset"]}, sort_keys=True, default=str)
    if (not st.session_state["preview_dirty"]) and (st.session_state["preview_draft_sig"] != base_sig or st.session_state["preview_draft_week"] is None):
      st.session_state["preview_draft_week"], _ = generate_next_week(base_ref, employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], seed_offset=st.session_state["preview_seed_offset"], history_weeks=weeks)
      st.session_state["preview_draft_sig"] = base_sig
    pw = ensure_week_struct(st.session_state["preview_draft_week"])
    m_act, m_pre = f"Semana Activa ({format_week_date_range(active_week['start_date'])})", f"Previsualizar Siguiente ({format_week_date_range(pw['start_date'])})"
    is_preview = st.radio("Modo de visualización", [m_act, m_pre], index=(0 if prev_week else 1), horizontal=True, key="t2_mode_radio") == m_pre

    p1, p2, p3, p4, p5 = st.columns([1.0, 1.0, 1.2, 1.4, 1.8])
    rules["min_work_between_off"] = int(p1.number_input("Mín. días trabajados entre L", 3, 6, value=int(rules["min_work_between_off"]), key="t2_min_work"))
    rules["max_consecutive"] = int(p2.number_input("Máx. días seguidos sin descanso", 5, 10, value=int(rules["max_consecutive"]), key="t2_max_cons"))
    with p3:
      st.write(""); st.write("")
      rules["rotate_after_off"] = st.checkbox("Rotar turno después de L", value=bool(rules["rotate_after_off"]), key="t2_rot")
    with p4:
      st.write(""); st.write("")
      if is_preview:
        if st.button("🔄 Rotar Nueva Semana", key="t2_rotate_preview_btn", use_container_width=True):
          csig = json.dumps(pw["assignments"], sort_keys=True)
          co = int(st.session_state["preview_seed_offset"])
          chosen_o = co + 1
          for step in range(1, 9):
            cw, _ = generate_next_week(base_ref, employees, role_configs, rules, scheduled_novedades=st.session_state["scheduled_novedades"], seed_offset=co + step, history_weeks=weeks)
            if json.dumps(cw["assignments"], sort_keys=True) != csig:
              chosen_o = co + step
              break
          st.session_state["preview_seed_offset"], st.session_state["preview_draft_sig"], st.session_state["preview_dirty"] = chosen_o, None, False
          st.rerun()
      elif st.button("🔄 Re-rotar Semana Actual", key="t2_rerotate_active_btn", use_container_width=True):
        reg, at_c = trigger_rerotate_active_week(employees, role_configs, rules)
        if reg:
          st.success(f"Semana '{reg['label']}' re-rotada ({at_c} turno(s) AT).")
          st.rerun()
    with p5:
      st.write(""); st.write("")
      if is_preview and st.button(f"💾 Guardar {pw['label']}", type="primary", key="t2_save_preview_btn", use_container_width=True):
        sw = copy.deepcopy(pw)
        st.session_state["weeks"].append(sw)
        st.session_state["active_week_idx"] = len(st.session_state["weeks"]) - 1
        st.session_state["preview_seed_offset"], st.session_state["preview_draft_week"], st.session_state["preview_draft_sig"], st.session_state["preview_dirty"] = 0, None, None, False
        st.success(f"¡Listo! '{sw['label']}' ya es la Semana Activa.")
        st.rerun()

    sched_novs = st.session_state["scheduled_novedades"]
    with st.expander(f"📅 Novedades programadas ({len(sched_novs)})"):
      for idx_n, nov in enumerate(sched_novs):
        en = next((e for e in employees if e["id"] == nov["emp_id"]), None)
        estr = f"{en['codigo']} {en['nombre']}" if en else nov["emp_id"]
        nc1, nc2 = st.columns([5, 1])
        bgn, fgn, bdn = get_novedad_badge_colors(nov["tipo"])
        nc1.markdown(f"<div style='padding:6px 10px;border-radius:6px;background:{bgn};color:{fgn};border:1px solid {bdn};font-size:12px;'><strong>{esc(estr)}</strong> · <strong>{esc(nov['tipo'])}</strong> · {esc(nov['start_date'])} → {esc(nov['end_date'])}</div>", unsafe_allow_html=True)
        if nc2.button("Quitar", key=f"t2_del_nov_{idx_n}"):
          st.session_state["scheduled_novedades"].pop(idx_n)
          st.session_state["preview_draft_sig"], st.session_state["preview_dirty"] = None, False
          st.rerun()
      render_novedad_form("t2_nov", employees, pw["start_date"], allow_rerotate=False, active_week_exists=True)

    eval_curr, eval_prev = (pw, weeks[-1]) if is_preview else (active_week, prev_week)
    with st.expander(f"✏️ Ajustar manualmente en {'la Nueva Semana Propuesta' if is_preview else 'la Semana Actual'}"):
      render_inline_week_cell_editor("t2_ed", eval_curr, employees, role_configs, is_preview_draft=is_preview)

    analyses = analyze_rotation(eval_curr, eval_prev, employees, role_configs, rules)
    act_an = [a for a in analyses if a["rot_status"] != "ABSENCE"]
    vdays = [a["days_before_off"] for a in act_an if a["days_before_off"] is not None]
    pr_txt = format_week_date_range(eval_prev["start_date"]) if eval_prev else None
    cr_txt = format_week_date_range(eval_curr["start_date"])
    sm1, sm2, sm3, sm4 = st.columns(4)
    sm1.metric("Ventana comparada", f"{pr_txt} → {cr_txt}" if pr_txt else cr_txt)
    sm2.metric("Promedio días antes de L", f"{round(sum(vdays) / len(vdays), 1) if vdays else 0} días")
    sm3.metric("Rotaciones aplicadas", f"{sum(1 for a in act_an if a['rot_status'] in ('ROTATED_AFTER_L', 'ROTATED_ON_MONDAY'))} / {len(act_an)}")
    sm4.metric("Intervalo fuera de rango", sum(1 for a in act_an if not a["off_ok"]))

    fc1, fc2 = st.columns([2, 2])
    c_an = fc1.selectbox("Filtrar cargo", ["TODOS"] + CARGOS_ORDEN, key="t2_cargo")
    only_b = fc2.checkbox("Mostrar solo sin rotación o alertas de descanso", key="t2_only_bad")
    f_an = sorted(analyses, key=lambda a: (CARGOS_ORDEN.index(a["emp"]["cargo"]) if a["emp"]["cargo"] in CARGOS_ORDEN else 99, a["emp"]["nombre"]))
    if c_an != "TODOS":
      f_an = [a for a in f_an if a["emp"]["cargo"] == c_an]
    if only_b:
      f_an = [a for a in f_an if not a["off_ok"] or not a["rest_ok"] or a["rot_status"] == "SAME_SHIFT"]

    def strip_html(cells, ws_iso):
      if not cells:
        return "<span style='color:#94A3B8;'>Sin semana previa</span>"
      boxes = []
      short_lbl = {"L": "LIBRE", "VACACIONES": "VAC", "SUSPEND": "SUSP", "INCAPACIDAD": "INCAP", "PERMISO": "PERM"}
      for d, c in enumerate(cells):
        bg, fg, brd = get_cell_colors(c)
        b = c.get("base", "")
        if b in short_lbl:
          l1, l2 = short_lbl[b], ""
        elif "-" in b:
          p1_h, p2_h = b.split("-", 1)
          l1, l2 = p1_h, f"-{p2_h}" + (" AT" if c.get("is_at") else "")
        else:
          l1, l2 = (b[:6] if b else "—"), ("AT" if c.get("is_at") else "")
        ddt = format_short_date(add_days_iso(ws_iso, d)) if ws_iso else ""
        dhdr = f"{SHORT_DAYS_ES[d]} {ddt}" if ddt else SHORT_DAYS_ES[d]
        subh = f"<div style='font-size:10px;font-weight:700;margin-top:1px;'>{esc(l2)}</div>" if l2 else ""
        boxes.append(f"<div class='pt-sbox' title='{DAYS_ES[d]} {ddt}: {esc(c.get('raw', ''))}' style='background:{bg};color:{fg};border:1px solid {brd};'><div style='font-size:10px;opacity:0.85;font-weight:700;margin-bottom:2px;white-space:nowrap;'>{dhdr}</div><div style='font-size:11px;font-weight:800;'>{esc(l1)}</div>{subh}</div>")
      return "<div class='pt-strip'>" + "".join(boxes) + "</div>"

    p_iso, c_iso = (eval_prev["start_date"] if eval_prev else None), eval_curr["start_date"]
    crows = []
    for a in f_an:
      e = a["emp"]
      d_txt = "—" if a["rot_status"] == "ABSENCE" else (f"{a['days_before_off']} días seg." if a["days_before_off"] is not None else f"Sin L ({a['max_seq']}d)")
      rh = a["rest_hours"]
      ename = f"{e['codigo']} {e['nombre']}"
      crows.append(
        f"<tr><td class='pt-td' style='min-width:190px;'><div style='font-weight:600;'>{esc(ename)}</div><div style='font-size:11px;color:#64748B;'>{esc(e['cargo'])}</div></td>"
        f"<td class='pt-td' style='min-width:540px;'>{strip_html(a['prev_cells'], p_iso)}</td>"
        f"<td class='pt-td' style='min-width:540px;'>{strip_html(a['curr_cells'], c_iso)}</td>"
        f"<td class='pt-td' style='text-align:center;font-weight:700;color:{'#047857' if a['off_ok'] else '#B45309'};'>{d_txt}</td>"
        f"<td class='pt-td' style='text-align:center;font-weight:700;color:{'#047857' if a['rest_ok'] else '#DC2626'};'>{f'{rh}h' if rh is not None else '—'}</td>"
        f"<td class='pt-td' style='color:{'#B45309' if a['rot_status'] == 'SAME_SHIFT' else '#0F172A'};min-width:220px;'>{esc(a['rot_detail'])}</td></tr>"
      )
    p_bdg = f"<span style='margin-left:6px;background:#E2E8F0;padding:2px 6px;border-radius:4px;font-size:11px;'>{pr_txt}</span>" if pr_txt else ""
    c_bdg = f"<span style='margin-left:6px;background:#E0F2FE;padding:2px 6px;border-radius:4px;font-size:11px;'>{cr_txt}</span>"
    st.markdown(f"<div class='pt-wrap'><table class='pt-tbl'><thead><tr><th class='pt-th'>Colaborador y Cargo</th><th class='pt-th'>Semana Anterior {p_bdg}</th><th class='pt-th'>{'Propuesta' if is_preview else 'Actual'} {c_bdg}</th><th class='pt-th'>Días p/ Descanso</th><th class='pt-th'>Horas en L</th><th class='pt-th'>Rotación tras L</th></tr></thead><tbody>{''.join(crows)}</tbody></table></div>", unsafe_allow_html=True)

with tab3:
  if not has_weeks:
    render_no_active_week_reminder("Cobertura y Apoyo AT")
  else:
    st.subheader("Detalle Diario de Códigos — Técnico de Operaciones y Apoyo AT")
    st.info("Regla activa: El turno de 19:00-27:00 NO puede ser cubierto por personal AT; debe cubrirlo un Técnico directo.")
    tech_cov = get_daily_tech_coverage(active_week, employees, role_configs)
    d_sel = st.selectbox("Seleccionar día para ver códigos de cobertura", DAYS_ES, index=0, key="t3_day_sel")
    day_cov = [r for r in tech_cov if r["day_idx"] == DAYS_ES.index(d_sel)]
    for col_d, item in zip(st.columns(max(1, len(day_cov))), day_cov):
      with col_d:
        sbg, sfg, stxt = ("#FEE2E2", "#991B1B", f"Falta {item['missing']}") if item["missing"] > 0 else ("#DCFCE7", "#166534", "Cubierto")
        dh = "".join(f"<div style='padding:4px 7px;margin:3px 0;border-radius:4px;background:#EFF6FF;border:1px solid #BFDBFE;font-size:12px;'><strong>{esc(m['codigo'])}</strong> — {esc(m['nombre'])} <span style='color:#1D4ED8;font-size:10px;font-weight:700;'>[Técnico]</span></div>" for m in item["direct_members"])
        ah = "".join(f"<div style='padding:4px 7px;margin:3px 0;border-radius:4px;background:#FDF2F8;border:1px solid #FBCFE8;font-size:12px;'><strong>{esc(m['codigo'])}</strong> — {esc(m['nombre'])} <span style='color:#9E3889;font-size:10px;font-weight:700;'>[AT]</span></div>" for m in item["at_members"])
        blk = (dh + ah) or "<div style='color:#94A3B8;font-size:12px;'>Sin cobertura asignada</div>"
        st.markdown(f"<div class='pt-card'><div style='display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;'><strong style='font-size:14px;'>{esc(item['shift_code'])}</strong><span style='background:{sbg};color:{sfg};padding:2px 8px;border-radius:5px;font-size:11px;font-weight:700;'>{item['total_assigned']}/{item['target']} · {stxt}</span></div><div style='font-size:11px;color:#64748B;margin-bottom:8px;'>{'Solo Técnico directo' if item['no_at'] else 'Acepta apoyo AT'}</div>{blk}</div>", unsafe_allow_html=True)

    st.divider()
    st.subheader("Cuadrícula Semanal de Tareas Sin Cubrir y Sobretiempo (ST)")
    render_uncovered_tasks_grid("t3", active_week, employees, role_configs)
    st.divider()
    render_overtime_manager("t3", active_week, active_idx, employees, role_configs)

    st.divider()
    st.subheader("Resumen Semanal de Códigos Técnico / AT")
    tech_cfg = role_configs.get("Técnico de Operaciones", {})
    t_rows = []
    for s in get_all_cargo_shifts(tech_cfg):
      rd = {"Turno": f"{s} ({'Solo Técnico' if is_tech_no_at(s) else 'Acepta AT'})", "Meta L-V": get_shift_target_for_day(tech_cfg, s, 0), "Meta Sáb": get_shift_target_for_day(tech_cfg, s, 5), "Meta Dom": get_shift_target_for_day(tech_cfg, s, 6)}
      for d in range(7):
        mc = next((x for x in tech_cov if x["day_idx"] == d and x["shift_code"] == s), None)
        cs = [m["codigo"] for m in (mc["direct_members"] if mc else [])] + [f"{m['codigo']}AT" for m in (mc["at_members"] if mc else [])]
        rd[SHORT_DAYS_ES[d]] = f"{mc['total_assigned'] if mc else 0}/{get_shift_target_for_day(tech_cfg, s, d)} [{', '.join(cs) if cs else '—'}]"
      t_rows.append(rd)
    st.dataframe(pd.DataFrame(t_rows), use_container_width=True, hide_index=True)

with tab4:
  st.subheader("Novedades Programadas")
  render_novedad_form("t4_nov", employees, active_week["start_date"] if active_week else current_monday_iso(), allow_rerotate=True, active_week_exists=has_weeks)
  for idx_n, nov in enumerate(st.session_state["scheduled_novedades"]):
    en = next((e for e in employees if e["id"] == nov["emp_id"]), None)
    estr = f"{en['codigo']} {en['nombre']}" if en else nov["emp_id"]
    c_n1, c_n2 = st.columns([5, 1])
    bgn, fgn, bdn = get_novedad_badge_colors(nov["tipo"])
    c_n1.markdown(f"<div style='padding:6px 10px;border-radius:6px;background:{bgn};color:{fgn};border:1px solid {bdn};font-size:12px;'><strong>{esc(estr)}</strong> · <strong>{esc(nov['tipo'])}</strong> · {esc(nov['start_date'])} → {esc(nov['end_date'])}</div>", unsafe_allow_html=True)
    if c_n2.button("Eliminar", key=f"t4_del_nov_{idx_n}"):
      st.session_state["scheduled_novedades"].pop(idx_n)
      st.rerun()

  st.divider()
  st.subheader("Reglas Automáticas de Descanso y Rotación")
  r1, r2, r3 = st.columns(3)
  rules["min_rest_between"] = int(r1.number_input("Descanso mínimo entre turnos (h)", 8, 16, value=int(rules["min_rest_between"]), key="t4_min_rest_between"))
  rules["min_rest_off"] = int(r2.number_input("Descanso en Día Libre L (h)", 12, 48, value=int(rules["min_rest_off"]), key="t4_min_rest_off"))
  rules["min_work_between_off"] = int(r3.number_input("Mín. días trabajados entre descansos", 3, 6, value=int(rules["min_work_between_off"]), key="t4_min_work"))
  r4, r5, r6, r7 = st.columns(4)
  rules["max_consecutive"] = int(r4.number_input("Máx. días seguidos sin descanso", 5, 10, value=int(rules["max_consecutive"]), key="t4_max_cons"))
  with r5:
    st.write(""); st.write("")
    rules["rotate_after_off"] = st.checkbox("Rotar turno después del L", value=bool(rules["rotate_after_off"]), key="t4_rot_off")
  with r6:
    st.write(""); st.write("")
    rules["auto_assign_at"] = st.checkbox("Auto-asignar cobertura AT", value=bool(rules["auto_assign_at"]), key="t4_auto_at")
  with r7:
    st.write(""); st.write("")
    rules["avoid_at_on_cap"] = st.checkbox("Evitar AT en turnos CAP", value=bool(rules.get("avoid_at_on_cap", True)), key="t4_avoid_cap")

  st.divider()
  st.subheader("Gestión de Turnos, Meta Diaria y Sobretiempo (ST) por Cargo")
  for cargo in CARGOS_ORDEN:
    cfg = role_configs[cargo]
    with st.expander(cargo, expanded=True):
      ot1, ot2 = st.columns([1.8, 1.2])
      cfg["overtime_enabled"] = ot1.checkbox(f"Permitir programar Sobretiempo (ST) en {cargo}", value=bool(cfg.get("overtime_enabled", True)), key=f"t4_ot_en_{cargo}")
      cfg["overtime_default_hours"] = float(ot2.number_input("Horas ST sugeridas por defecto", 0.5, 24.0, value=float(cfg.get("overtime_default_hours", 4.0)), step=0.5, key=f"t4_ot_hrs_{cargo}"))
      a1, a2, a3, a4, a5 = st.columns([2.0, 0.8, 0.8, 0.8, 1.0])
      ns_raw = a1.text_input("Nuevo turno (HH:MM-HH:MM)", placeholder="Ej. 07:00-15:00", key=f"t4_new_s_{cargo}")
      nwk, nsat, nsun = int(a2.number_input("Lun–Vie", 0, 20, value=1, key=f"t4_new_wk_{cargo}")), int(a3.number_input("Sáb", 0, 20, value=1, key=f"t4_new_sat_{cargo}")), int(a4.number_input("Dom", 0, 20, value=1, key=f"t4_new_sun_{cargo}"))
      with a5:
        st.write(""); st.write("")
        if st.button("Crear turno", key=f"t4_add_s_btn_{cargo}", use_container_width=True):
          norm = normalize_shift_code(ns_raw)
          if not norm:
            st.error("Usa formato HH:MM-HH:MM.")
          else:
            if norm not in cfg["rotation_pool"]:
              cfg["rotation_pool"].append(norm)
            cfg["daily_targets"][norm], cfg.setdefault("saturday_targets", {})[norm], cfg.setdefault("sunday_targets", {})[norm] = nwk, nsat, nsun
            st.rerun()
      s_all = get_all_cargo_shifts(cfg)
      for s in s_all:
        cu, cd, cn, cr, cw, cs, csu, cdel = st.columns([0.45, 0.45, 1.4, 0.7, 0.9, 0.9, 0.9, 0.55])
        if cu.button("↑", key=f"up_{cargo}_{s}", disabled=(s not in cfg["rotation_pool"] or cfg["rotation_pool"].index(s) == 0)):
          p = cfg["rotation_pool"].index(s)
          cfg["rotation_pool"][p - 1], cfg["rotation_pool"][p] = cfg["rotation_pool"][p], cfg["rotation_pool"][p - 1]
          st.rerun()
        if cd.button("↓", key=f"dn_{cargo}_{s}", disabled=(s not in cfg["rotation_pool"] or cfg["rotation_pool"].index(s) == len(cfg["rotation_pool"]) - 1)):
          p = cfg["rotation_pool"].index(s)
          cfg["rotation_pool"][p + 1], cfg["rotation_pool"][p] = cfg["rotation_pool"][p], cfg["rotation_pool"][p + 1]
          st.rerun()
        ed_c = cn.text_input("Horario", value=s, key=f"ren_txt_{cargo}_{s}", label_visibility="collapsed")
        if cr.button("Ren.", key=f"ren_btn_{cargo}_{s}"):
          ne = normalize_shift_code(ed_c)
          if ne and ne != s:
            cfg["rotation_pool"] = [ne if x == s else x for x in cfg["rotation_pool"]]
            for tk in ("daily_targets", "saturday_targets", "sunday_targets"):
              if s in cfg.setdefault(tk, {}):
                cfg[tk][ne] = cfg[tk].pop(s)
            st.rerun()
        cfg["daily_targets"][s] = int(cw.number_input("Lun–Vie", 0, 20, value=int(cfg["daily_targets"].get(s, 0)), key=f"tgt_wk_{cargo}_{s}"))
        cfg.setdefault("saturday_targets", {})[s] = int(cs.number_input("Sáb", 0, 20, value=int(cfg.get("saturday_targets", {}).get(s, cfg["daily_targets"].get(s, 0))), key=f"tgt_sat_{cargo}_{s}"))
        cfg.setdefault("sunday_targets", {})[s] = int(csu.number_input("Dom", 0, 20, value=int(cfg.get("sunday_targets", {}).get(s, cfg["daily_targets"].get(s, 0))), key=f"tgt_sun_{cargo}_{s}"))
        if cdel.button("✕", key=f"del_s_{cargo}_{s}", disabled=len(s_all) <= 1):
          cfg["rotation_pool"] = [x for x in cfg["rotation_pool"] if x != s]
          for tk in ("daily_targets", "saturday_targets", "sunday_targets"):
            cfg.get(tk, {}).pop(s, None)
          st.rerun()
  if st.button("Aplicar reglas y Re-rotar semana activa", type="primary", disabled=not has_weeks, key="t4_apply_rerotate_btn"):
    reg, at_c = trigger_rerotate_active_week(employees, role_configs, rules)
    if reg:
      st.success(f"Reglas aplicadas a '{reg['label']}' ({at_c} turno(s) AT).")
      st.rerun()

  st.divider()
  st.subheader("Directorio de Personal, Habilitación AT y Sobretiempo (ST)")
  with st.expander("➕ Agregar nuevo colaborador al directorio"):
    ne1, ne2, ne3, ne4 = st.columns([0.9, 1.8, 1.6, 0.9])
    ncod, nnom, ncar, nat = ne1.text_input("Código", key="t4_new_emp_cod"), ne2.text_input("Nombre completo", key="t4_new_emp_nom"), ne3.selectbox("Cargo", CARGOS_ORDEN, key="t4_new_emp_car"), ne4.checkbox("Habilitado AT", value=False, key="t4_new_emp_at")
    ns1, ns2, ns3, ns4 = st.columns([0.9, 0.9, 2.5, 0.9])
    nst_en = ns1.checkbox("Habilitado ST", value=False, key="t4_new_emp_st")
    nst_hrs = float(ns2.number_input("Cant. horas ST", 0.5, 48.0, value=8.0, step=0.5, key="t4_new_emp_st_h"))
    nst_cargos = ns3.multiselect("Puesto / Cargo para ST", CARGOS_ORDEN, default=[ncar], key="t4_new_emp_st_c")
    with ns4:
      st.write(""); st.write("")
      if st.button("Agregar", type="primary", key="t4_new_emp_btn", use_container_width=True):
        cc, nm = ncod.strip(), nnom.strip()
        if cc and nm and not any(x["codigo"] == cc or x["id"] == cc for x in employees):
          employees.append({
            "id": cc, "codigo": cc, "nombre": nm, "cargo": ncar,
            "puede_at": bool(nat and ncar in ("Analista de Operaciones", "Auxiliar de Operaciones")),
            "activo": True, "puede_st": bool(nst_en), "st_hours": nst_hrs,
            "st_cargos": list(nst_cargos) if nst_cargos else [ncar],
          })
          for w in st.session_state["weeks"]:
            w["assignments"].setdefault(cc, [parse_raw_cell("") for _ in range(7)])
          st.rerun()
        else:
          st.error("Verifica que el código y nombre sean válidos y no estén duplicados.")

  df1, df2, df3, df4 = st.columns([1.8, 1.4, 1.1, 1.1])
  dq = df1.text_input("Buscar en directorio", key="t4_dir_q")
  dc = df2.selectbox("Filtrar por cargo", ["TODOS"] + CARGOS_ORDEN, key="t4_dir_cargo")
  ds = df3.selectbox("Estado", ["Todos", "Solo Activos", "Solo Desactivados"], key="t4_dir_status")
  dst = df4.selectbox("Filtro ST", ["Todos", "Solo con ST", "Sin ST"], key="t4_dir_st_f")
  dlist = sorted([ensure_employee_struct(x) for x in employees], key=lambda x: (CARGOS_ORDEN.index(x["cargo"]) if x["cargo"] in CARGOS_ORDEN else 99, x["nombre"]))
  if dc != "TODOS":
    dlist = [x for x in dlist if x["cargo"] == dc]
  if ds == "Solo Activos":
    dlist = [x for x in dlist if x["activo"]]
  elif ds == "Solo Desactivados":
    dlist = [x for x in dlist if not x["activo"]]
  if dst == "Solo con ST":
    dlist = [x for x in dlist if x.get("puede_st")]
  elif dst == "Sin ST":
    dlist = [x for x in dlist if not x.get("puede_st")]
  if dq.strip():
    q = dq.strip().lower()
    dlist = [x for x in dlist if q in x["nombre"].lower() or q in x["codigo"].lower()]
  ba1, ba2 = st.columns([1.6, 1.6])
  if ba1.button("Habilitar ST a visibles", key="t4_bulk_st_on", use_container_width=True):
    for e in dlist:
      if e["activo"]:
        e["puede_st"] = True
        st.session_state[f"t4_st_en_{e['id']}"] = True
    st.rerun()
  if ba2.button("Deshabilitar ST a visibles", key="t4_bulk_st_off", use_container_width=True):
    for e in dlist:
      e["puede_st"] = False
      st.session_state[f"t4_st_en_{e['id']}"] = False
    st.rerun()
  h1, h2, h3, h4, h5, h6, h7, h8 = st.columns([0.65, 1.35, 1.4, 0.75, 0.75, 0.9, 2.0, 0.9])
  h1.markdown("**Código**"); h2.markdown("**Nombre**"); h3.markdown("**Cargo Base**"); h4.markdown("**AT**")
  h5.markdown("**Hab. ST**"); h6.markdown("**Horas ST**"); h7.markdown("**Puesto / Cargo para ST**"); h8.markdown("**Estado**")
  for e in dlist:
    eid = e["id"]
    ec1, ec2, ec3, ec4, ec5, ec6, ec7, ec8 = st.columns([0.65, 1.35, 1.4, 0.75, 0.75, 0.9, 2.0, 0.9])
    ec1.write(e["codigo"])
    ec2.write(e["nombre"] if e["activo"] else f"~~{e['nombre']}~~ _(Desact.)_")
    ec3.write(e["cargo"])
    if e["cargo"] in ("Analista de Operaciones", "Auxiliar de Operaciones") and e["activo"]:
      e["puede_at"] = ec4.checkbox("AT", value=e["puede_at"], key=f"t4_at_{eid}")
    else:
      ec4.caption("—")
    if e["activo"]:
      e["puede_st"] = ec5.checkbox("ST", value=bool(e.get("puede_st", False)), key=f"t4_st_en_{eid}")
      e["st_hours"] = float(ec6.number_input("Hrs ST", 0.5, 48.0, value=float(e.get("st_hours", 8.0) or 8.0), step=0.5, disabled=(not e["puede_st"]), key=f"t4_st_hrs_{eid}", label_visibility="collapsed"))
      sel_st_c = ec7.multiselect("Cargos ST", CARGOS_ORDEN, default=e.get("st_cargos", [e["cargo"]]), disabled=(not e["puede_st"]), key=f"t4_st_cargos_{eid}", label_visibility="collapsed")
      e["st_cargos"] = sel_st_c if sel_st_c else [e["cargo"]]
    else:
      ec5.caption("—"); ec6.caption("—"); ec7.caption("—")
    if ec8.button("Desactivar" if e["activo"] else "Reactivar", key=f"t4_tog_{eid}", use_container_width=True):
      e["activo"] = not e["activo"]
      st.rerun()

with tab5:
  st.subheader("Cargar Programación como Semana Activa (Excel o Pegado)")
  ic1, ic2 = st.columns([1.4, 2.2])
  imp_iso = ic1.date_input("Lunes de inicio", value=dt.date.fromisoformat(current_monday_iso())).strftime("%Y-%m-%d")
  rep_all = ic2.radio("Modo al importar", ["Agregar semana y conservar historial/personal", "Reemplazar todas las semanas y directorio"], horizontal=True, key="t5_imp_mode").startswith("Reemplazar")

  def finalize_import(new_emps, new_week):
    if rep_all or not st.session_state["weeks"]:
      st.session_state["employees"], st.session_state["weeks"], st.session_state["active_week_idx"] = new_emps, [new_week], 0
    else:
      push_undo("Importar semana")
      ex = {e["id"]: e for e in st.session_state["employees"]}
      for ne in new_emps:
        if ne["id"] not in ex:
          st.session_state["employees"].append(ne)
        else:
          ex[ne["id"]]["nombre"], ex[ne["id"]]["cargo"] = ne["nombre"], ne["cargo"]
      idx_s = next((i for i, w in enumerate(st.session_state["weeks"]) if w["start_date"] == new_week["start_date"]), None)
      if idx_s is not None:
        st.session_state["weeks"][idx_s], st.session_state["active_week_idx"] = new_week, idx_s
      else:
        st.session_state["weeks"].append(new_week)
        st.session_state["active_week_idx"] = len(st.session_state["weeks"]) - 1
    st.session_state["rerotate_offset"] = st.session_state["preview_seed_offset"] = 0
    st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"] = False

  cu, cp = st.columns(2)
  with cu:
    st.markdown("**Opción 1: Subir archivo Excel (.xlsx / .xlsm / .xls)**")
    up_file = st.file_uploader("Archivo Excel con CODIGO, NOMBRE, CARGO y LUNES..DOMINGO", type=["xlsx", "xlsm", "xls"])
    if up_file is not None and st.button("Cargar archivo Excel", type="primary"):
      try:
        ne, nw = parse_dataframe_to_roster(pd.read_excel(up_file), imp_iso, employees)
        finalize_import(ne, nw)
        st.success(f"Cargados {len(ne)} colaboradores.")
        st.rerun()
      except Exception as exc:
        st.error(f"Error al importar Excel: {exc}")
  with cp:
    st.markdown("**Opción 2: Pegar celdas desde Excel (Ctrl + C / Ctrl + V)**")
    pasted = st.text_area("Pega aquí desde CODIGO hasta DOMINGO", height=180)
    if st.button("Cargar tabla pegada", type="primary"):
      try:
        ne, nw = parse_pasted_text_to_roster(pasted, imp_iso, employees)
        finalize_import(ne, nw)
        st.success(f"Cargados {len(ne)} colaboradores.")
        st.rerun()
      except Exception as exc:
        st.error(f"Error al interpretar texto pegado: {exc}")

  st.divider()
  st.subheader("Respaldo Completo (.json)")
  b1, b2 = st.columns(2)
  with b1:
    bjson = json.dumps({k: st.session_state[k] for k in ("employees", "weeks", "active_week_idx", "role_configs", "rules", "scheduled_novedades")}, ensure_ascii=False, indent=2)
    st.download_button("Descargar respaldo (.json)", data=bjson.encode("utf-8"), file_name=f"Respaldo_Planificador_{current_monday_iso()}.json", mime="application/json", use_container_width=True)
  with b2:
    ujson = st.file_uploader("Restaurar respaldo (.json)", type=["json"], key="t5_up_json")
    if ujson is not None and st.button("Restaurar espacio de trabajo", key="t5_restore_json", use_container_width=True):
      try:
        d = json.loads(ujson.read().decode("utf-8"))
        for k in [k for k in st.session_state if k.startswith(("t4_at_", "t4_st_en_", "t4_st_hrs_", "t4_st_cargos_"))]:
          del st.session_state[k]
        st.session_state["employees"] = [ensure_employee_struct(e) for e in d.get("employees", copy.deepcopy(SEED_EMPLOYEES))]
        st.session_state["weeks"] = [ensure_week_struct(w) for w in d.get("weeks", [])]
        st.session_state["active_week_idx"] = int(d.get("active_week_idx", 0))
        st.session_state["role_configs"] = d.get("role_configs", copy.deepcopy(DEFAULT_ROLE_CONFIGS))
        st.session_state["rules"] = d.get("rules", copy.deepcopy(DEFAULT_RULES))
        st.session_state["scheduled_novedades"] = d.get("scheduled_novedades", [])
        st.session_state["preview_draft_sig"], st.session_state["preview_dirty"] = None, False
        st.rerun()
      except Exception as exc:
        st.error(f"Error al restaurar JSON: {exc}")

  st.divider()
  c_s, c_r = st.columns(2)
  if c_s.button("Cargar plantilla de ejemplo (opcional)", key="t5_load_seed", use_container_width=True):
    st.session_state["employees"], st.session_state["weeks"], st.session_state["active_week_idx"] = copy.deepcopy(SEED_EMPLOYEES), [seed_week()], 0
    st.session_state["rerotate_offset"] = st.session_state["preview_seed_offset"] = 0
    st.session_state["preview_draft_week"] = st.session_state["preview_draft_sig"] = None
    st.session_state["preview_dirty"] = False
    st.rerun()
  if c_r.button("Restaurar turnos y reglas por defecto", key="t5_reset_defaults", use_container_width=True):
    st.session_state["role_configs"], st.session_state["rules"], st.session_state["preview_draft_sig"] = copy.deepcopy(DEFAULT_ROLE_CONFIGS), copy.deepcopy(DEFAULT_RULES), None
    st.rerun()
