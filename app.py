"""
Registro de Embarazadas para Investigación
Streamlit + SQLite + exportación Excel anonimizada por semana gestacional/calendario.

Autor sugerido: Dr. Olano Ricardo Daniel - Cardiólogo Hipertensólogo.
Uso: streamlit run app.py
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import io
import json
import os
import re
import shutil
import sqlite3
import unicodedata
import uuid
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import pandas as pd
import streamlit as st

APP_TITLE = "Registro de Embarazadas para Investigación"
APP_VERSION = "1.0.0"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.getenv("EMB_DATA_DIR", BASE_DIR / "data"))
EXPORT_DIR = DATA_DIR / "exports"
DB_PATH = DATA_DIR / "embarazadas_research.sqlite3"
METADATA_PATH = BASE_DIR / "variables_embarazadas.json"

SECTION_ORDER = [
    "Ingreso / Antecedentes",
    "Semana 14",
    "Semana 20",
    "Semana 30",
    "Nacimiento / Evento",
    "Puerperio 3 meses",
    "Puerperio 6 meses",
    "Puerperio 12 meses",
    "Sueño / MDPA-MAPA",
    "Hijo / MDPA nocturna",
    "Otros",
]

IDENTIFIER_NAMES = {"dni", "apellido", "nombre", "domicilio", "telefono", "teléfono", "partido"}
DEFAULT_SALT = "CAMBIAR_ESTE_SALT_EN_PRODUCCION"

# -----------------------------------------------------------------------------
# Configuración y utilidades
# -----------------------------------------------------------------------------

def app_secret(name: str, default: str = "") -> str:
    """Lee secretos desde st.secrets o variables de entorno."""
    try:
        if name in st.secrets:
            return str(st.secrets[name])
    except Exception:
        pass
    return os.getenv(name, default)


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = s.lower()
    s = re.sub(r"[^a-z0-9]+", "_", s).strip("_")
    return s


def slugify(value: Any) -> str:
    s = normalize_text(value)
    if not s:
        s = "campo"
    if s[0].isdigit():
        s = "v_" + s
    return s[:80]


def now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def get_salt() -> str:
    return app_secret("EMB_RESEARCH_SALT", DEFAULT_SALT)


def stable_hash(value: Any, length: int = 16) -> str:
    raw = str(value or "").strip()
    salt = get_salt()
    return hashlib.sha256(f"{salt}|{raw}".encode("utf-8")).hexdigest()[:length]


def patient_uid_from_row(row: Dict[str, Any], meta: Dict[str, Any]) -> str:
    key_by_norm = {normalize_text(f["source_name"]): f["key"] for f in meta["fields"]}
    dni_key = key_by_norm.get("dni")
    id_key = key_by_norm.get("id")
    dni = row.get(dni_key, "") if dni_key else ""
    local_id = row.get(id_key, "") if id_key else ""
    if str(dni).strip():
        return "EMB-" + stable_hash(dni, 12).upper()
    if str(local_id).strip():
        return "EMB-ID-" + stable_hash(local_id, 12).upper()
    return "EMB-RND-" + uuid.uuid4().hex[:12].upper()


def hash_password(password: str, salt: Optional[str] = None) -> str:
    salt = salt or uuid.uuid4().hex
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000)
    return f"pbkdf2_sha256${salt}${base64.b64encode(dk).decode('ascii')}"


def verify_password(password: str, stored: str) -> bool:
    try:
        algo, salt, encoded = stored.split("$", 2)
        if algo != "pbkdf2_sha256":
            return False
        candidate = hash_password(password, salt)
        return hmac.compare_digest(candidate, stored)
    except Exception:
        return False


def safe_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, float) and pd.isna(value):
        return None
    s = str(value).strip().replace(",", ".")
    if s == "" or s.lower() in {"nan", "none", "nat"}:
        return None
    try:
        return float(s)
    except Exception:
        return None


def safe_str(value: Any) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, float) and pd.isna(value):
        return None
    s = str(value).strip()
    return s if s else None


def coerce_value(value: Any, field_type: str) -> Any:
    if value is None:
        return None
    if isinstance(value, float) and pd.isna(value):
        return None
    if str(value).strip() == "":
        return None
    if field_type in {"Numérico", "Cálculo (Numérico)"}:
        return safe_float(value)
    if field_type == "Fecha":
        # Guardar fechas en formato ISO para robustez e interoperabilidad.
        try:
            dt = pd.to_datetime(value, dayfirst=True, errors="coerce")
            if pd.isna(dt):
                return safe_str(value)
            return dt.date().isoformat()
        except Exception:
            return safe_str(value)
    return safe_str(value)


@st.cache_data(show_spinner=False)
def load_metadata() -> Dict[str, Any]:
    with open(METADATA_PATH, "r", encoding="utf-8") as fh:
        meta = json.load(fh)
    return meta


def fields_by_section(meta: Dict[str, Any], include_calculated: bool = True) -> Dict[str, List[Dict[str, Any]]]:
    sections: Dict[str, List[Dict[str, Any]]] = {s: [] for s in SECTION_ORDER}
    for f in meta["fields"]:
        if not include_calculated and f.get("is_calculated"):
            continue
        sections.setdefault(f.get("section", "Otros"), []).append(f)
    return sections


def selected_field_keys(meta: Dict[str, Any], sections: Iterable[str], include_calculated: bool = True) -> List[str]:
    out = []
    sec_set = set(sections)
    for f in meta["fields"]:
        if f.get("section") in sec_set and (include_calculated or not f.get("is_calculated")):
            out.append(f["key"])
    return out


def source_label_by_key(meta: Dict[str, Any]) -> Dict[str, str]:
    return {f["key"]: f["source_name"] for f in meta["fields"]}


def field_by_key(meta: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    return {f["key"]: f for f in meta["fields"]}


def find_key(meta: Dict[str, Any], source_name: str) -> Optional[str]:
    target = normalize_text(source_name)
    for f in meta["fields"]:
        if normalize_text(f["source_name"]) == target:
            return f["key"]
    return None

# -----------------------------------------------------------------------------
# Base de datos
# -----------------------------------------------------------------------------

def connect() -> sqlite3.Connection:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.execute("PRAGMA journal_mode=WAL;")
    con.execute("PRAGMA foreign_keys=ON;")
    return con


def init_db() -> None:
    con = connect()
    cur = con.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            username TEXT PRIMARY KEY,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'investigador',
            active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS patients (
            patient_uid TEXT PRIMARY KEY,
            dni_hash TEXT,
            dni_last4 TEXT,
            initials TEXT,
            risk_label TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS records (
            patient_uid TEXT PRIMARY KEY REFERENCES patients(patient_uid) ON DELETE CASCADE,
            data_json TEXT NOT NULL,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            created_by TEXT,
            updated_by TEXT
        );
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ts TEXT NOT NULL,
            username TEXT,
            action TEXT NOT NULL,
            patient_uid TEXT,
            detail TEXT
        );
        """
    )
    cur.execute("CREATE INDEX IF NOT EXISTS idx_audit_ts ON audit_log(ts);")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_patients_dni_hash ON patients(dni_hash);")

    admin_user = app_secret("EMB_ADMIN_USER", "admin")
    admin_pass = app_secret("EMB_ADMIN_PASSWORD", "admin123")
    exists = cur.execute("SELECT 1 FROM users WHERE username=?", (admin_user,)).fetchone()
    if not exists:
        cur.execute(
            "INSERT INTO users(username, password_hash, role, active, created_at) VALUES(?,?,?,?,?)",
            (admin_user, hash_password(admin_pass), "admin", 1, now_iso()),
        )
    con.commit()
    con.close()


def audit(username: str, action: str, patient_uid: str = "", detail: str = "") -> None:
    con = connect()
    con.execute(
        "INSERT INTO audit_log(ts, username, action, patient_uid, detail) VALUES(?,?,?,?,?)",
        (now_iso(), username, action, patient_uid, detail[:1000]),
    )
    con.commit()
    con.close()


def get_user(username: str) -> Optional[Dict[str, Any]]:
    con = connect()
    row = con.execute("SELECT username, password_hash, role, active FROM users WHERE username=?", (username,)).fetchone()
    con.close()
    if not row:
        return None
    return {"username": row[0], "password_hash": row[1], "role": row[2], "active": bool(row[3])}


def create_user(username: str, password: str, role: str) -> None:
    con = connect()
    con.execute(
        "INSERT OR REPLACE INTO users(username, password_hash, role, active, created_at) VALUES(?,?,?,?,?)",
        (username, hash_password(password), role, 1, now_iso()),
    )
    con.commit()
    con.close()


def save_patient_record(patient_uid: str, data: Dict[str, Any], meta: Dict[str, Any], username: str) -> None:
    fkey = field_by_key(meta)
    dni_key = find_key(meta, "DNI")
    apellido_key = find_key(meta, "Apellido")
    nombre_key = find_key(meta, "Nombre")
    riesgo_key = find_key(meta, "RIESGO DE EMBARAZO")

    dni = str(data.get(dni_key, "") or "").strip() if dni_key else ""
    apellido = str(data.get(apellido_key, "") or "").strip() if apellido_key else ""
    nombre = str(data.get(nombre_key, "") or "").strip() if nombre_key else ""
    initials = "".join([x[:1].upper() for x in [nombre, apellido] if x])[:4]
    risk = str(data.get(riesgo_key, "") or "").strip() if riesgo_key else ""

    # Por defecto no guardamos DNI completo dentro de data_json; solo hash y últimos 4.
    if dni_key and data.get(dni_key):
        data = dict(data)
        data[dni_key] = None
    dni_hash = stable_hash(dni, 32) if dni else None
    dni_last4 = dni[-4:] if dni else None

    # Normalización final por tipo.
    clean: Dict[str, Any] = {}
    for key, value in data.items():
        if key in fkey:
            clean[key] = coerce_value(value, fkey[key].get("field_type", "Texto"))
        else:
            clean[key] = safe_str(value)
    clean = compute_derived(clean, meta)

    con = connect()
    cur = con.cursor()
    cur.execute(
        """
        INSERT INTO patients(patient_uid, dni_hash, dni_last4, initials, risk_label, created_at, updated_at)
        VALUES(?,?,?,?,?,?,?)
        ON CONFLICT(patient_uid) DO UPDATE SET
            dni_hash=excluded.dni_hash,
            dni_last4=excluded.dni_last4,
            initials=excluded.initials,
            risk_label=excluded.risk_label,
            updated_at=excluded.updated_at
        """,
        (patient_uid, dni_hash, dni_last4, initials, risk, now_iso(), now_iso()),
    )
    exists = cur.execute("SELECT 1 FROM records WHERE patient_uid=?", (patient_uid,)).fetchone()
    if exists:
        cur.execute(
            "UPDATE records SET data_json=?, updated_at=?, updated_by=? WHERE patient_uid=?",
            (json.dumps(clean, ensure_ascii=False), now_iso(), username, patient_uid),
        )
    else:
        cur.execute(
            "INSERT INTO records(patient_uid, data_json, created_at, updated_at, created_by, updated_by) VALUES(?,?,?,?,?,?)",
            (patient_uid, json.dumps(clean, ensure_ascii=False), now_iso(), now_iso(), username, username),
        )
    con.commit()
    con.close()
    audit(username, "SAVE_RECORD", patient_uid, "Registro guardado/actualizado")


def load_records_df() -> pd.DataFrame:
    con = connect()
    patients = pd.read_sql_query("SELECT * FROM patients", con)
    records = pd.read_sql_query("SELECT * FROM records", con)
    con.close()
    if records.empty:
        return pd.DataFrame()
    expanded = []
    for _, r in records.iterrows():
        data = json.loads(r["data_json"] or "{}")
        data["patient_uid"] = r["patient_uid"]
        data["created_at"] = r["created_at"]
        data["updated_at"] = r["updated_at"]
        data["created_by"] = r.get("created_by", None)
        data["updated_by"] = r.get("updated_by", None)
        expanded.append(data)
    df = pd.DataFrame(expanded)
    if not patients.empty:
        df = df.merge(patients[["patient_uid", "dni_last4", "initials", "risk_label"]], on="patient_uid", how="left")
    return df


def list_patients(limit: int = 5000) -> pd.DataFrame:
    con = connect()
    df = pd.read_sql_query(
        "SELECT patient_uid, dni_last4, initials, risk_label, created_at, updated_at FROM patients ORDER BY updated_at DESC LIMIT ?",
        con,
        params=(limit,),
    )
    con.close()
    return df


def load_patient(patient_uid: str) -> Dict[str, Any]:
    con = connect()
    row = con.execute("SELECT data_json FROM records WHERE patient_uid=?", (patient_uid,)).fetchone()
    con.close()
    if not row:
        return {}
    return json.loads(row[0])

# -----------------------------------------------------------------------------
# Variables derivadas
# -----------------------------------------------------------------------------

def avg_values(data: Dict[str, Any], keys: Iterable[Optional[str]]) -> Optional[float]:
    vals = []
    for k in keys:
        if not k:
            continue
        v = safe_float(data.get(k))
        if v is not None:
            vals.append(v)
    if not vals:
        return None
    return round(sum(vals) / len(vals), 2)


def compute_derived(data: Dict[str, Any], meta: Dict[str, Any]) -> Dict[str, Any]:
    out = dict(data)
    # EVENTO1: PE/eclampsia/HELLP.
    evento = find_key(meta, "EVENTO1")
    pre = find_key(meta, "Preeclampsia")
    ecl = find_key(meta, "Eclampsia")
    help_key = find_key(meta, "HELP")
    if evento:
        event_yes = any(safe_float(out.get(k)) == 1 for k in [pre, ecl, help_key] if k)
        out[evento] = "S" if event_yes else "N"

    # Promedios de consultorio por semana y puerperio cuando existan.
    derived_specs = [
        ("prom_consultorio_pas_s14", ["S14 PAS1", "S14 PAS2", "S14 PAS3"]),
        ("prom_consultorio_pad_s14", ["S14 PAD1", "S14 PAD2", "S14 PAD3"]),
        ("prom_consultorio_pas_s20", ["S20_PAS1", "S20_PAS2", "S20_PAS3"]),
        ("prom_consultorio_pad_s20", ["S20_PAD1", "S20_PAD2", "S20_PAD3"]),
        ("prom_consultorio_pas_s30", ["S30__PAS1", "S30__PAS2", "S30__PAS3"]),
        ("prom_consultorio_pad_s30", ["S30__PAD1", "S30__PAD2", "S30__PAD3"]),
        ("pas_avg_puerp_3m_calc_app", ["PAS1 puerp 3m", "PAS2 puerp 3m", "PAS3 puerp 3m"]),
        ("pad_avg_puerp_3m_calc_app", ["PAD1 puerp 3m", "PAD2 puerp 3m", "PAD3 puerp 3m"]),
        ("pas_avg_puerp_12m_calc_app", ["PAS1 puerp 12m", "PAS2 puerp 12m", "PAS3 puerp 12m"]),
        ("pad_avg_puerp_12m_calc_app", ["PAD1 puerp 12m", "PAD2 puerp 12m", "PAD3 puerp 12m"]),
    ]
    for new_key, src_names in derived_specs:
        src_keys = [find_key(meta, s) for s in src_names]
        value = avg_values(out, src_keys)
        if value is not None:
            out[new_key] = value
    return out

# -----------------------------------------------------------------------------
# Importación / exportación
# -----------------------------------------------------------------------------

def read_uploaded_table(uploaded_file: Any) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        try:
            return pd.read_csv(uploaded_file, sep=None, engine="python")
        except Exception:
            uploaded_file.seek(0)
            return pd.read_csv(uploaded_file, sep=";")
    return pd.read_excel(uploaded_file)


def map_import_dataframe(df: pd.DataFrame, meta: Dict[str, Any]) -> Tuple[pd.DataFrame, Dict[str, str], List[str]]:
    norm_to_key = {normalize_text(f["source_name"]): f["key"] for f in meta["fields"]}
    norm_to_key.update({normalize_text(f["key"]): f["key"] for f in meta["fields"]})
    mapping: Dict[str, str] = {}
    missing: List[str] = []
    for col in df.columns:
        n = normalize_text(col)
        if n in norm_to_key:
            mapping[col] = norm_to_key[n]
        else:
            # tolerancia: comparar con espacios/guiones bajos y prefijos dobles de FileMaker
            n2 = n.replace("__", "_")
            found = norm_to_key.get(n2)
            if found:
                mapping[col] = found
            else:
                missing.append(str(col))
    mapped = df.rename(columns=mapping)
    allowed = [f["key"] for f in meta["fields"]]
    keep = [c for c in mapped.columns if c in allowed]
    return mapped[keep].copy(), mapping, missing


def import_dataframe_to_db(df: pd.DataFrame, meta: Dict[str, Any], username: str) -> Tuple[int, int]:
    inserted = 0
    skipped = 0
    fkey = field_by_key(meta)
    for _, row in df.iterrows():
        data = {}
        for key, val in row.to_dict().items():
            if key in fkey:
                data[key] = coerce_value(val, fkey[key].get("field_type", "Texto"))
        if not any(v is not None and str(v).strip() != "" for v in data.values()):
            skipped += 1
            continue
        uid = patient_uid_from_row(data, meta)
        save_patient_record(uid, data, meta, username)
        inserted += 1
    return inserted, skipped


def export_dataframe(meta: Dict[str, Any], sections: List[str], include_pii: bool = False) -> Dict[str, pd.DataFrame]:
    df = load_records_df()
    if df.empty:
        return {}
    label_map = source_label_by_key(meta)
    base_cols = ["patient_uid", "initials", "risk_label", "created_at", "updated_at"]
    if include_pii:
        base_cols.append("dni_last4")
    # jamás exportar DNI completo: no se almacena en data_json.
    base_cols = [c for c in base_cols if c in df.columns]

    sheets: Dict[str, pd.DataFrame] = {}
    for sec in sections:
        keys = selected_field_keys(meta, [sec], include_calculated=True)
        extra_derived = [c for c in df.columns if c.endswith("_calc_app") or c.startswith("prom_consultorio_")]
        cols = base_cols + [k for k in keys if k in df.columns] + extra_derived
        cols = list(dict.fromkeys(cols))
        if not cols:
            continue
        out = df[cols].copy()
        rename = {k: label_map.get(k, k) for k in out.columns}
        out = out.rename(columns=rename)
        sheets[sec[:31]] = out
    return sheets


def build_excel_bytes(sheets: Dict[str, pd.DataFrame]) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, sdf in sheets.items():
            safe_sheet = re.sub(r"[\\/*?:\[\]]", "_", sheet_name)[:31]
            sdf.to_excel(writer, sheet_name=safe_sheet, index=False)
            ws = writer.book[safe_sheet]
            ws.freeze_panes = "A2"
            for col_cells in ws.columns:
                header = str(col_cells[0].value or "")
                max_len = min(max(len(header), 10), 42)
                ws.column_dimensions[col_cells[0].column_letter].width = max_len + 2
    return output.getvalue()


def save_secure_export(excel_bytes: bytes, label: str) -> Path:
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe = slugify(label)[:40]
    path = EXPORT_DIR / f"export_{safe}_{ts}.xlsx"
    path.write_bytes(excel_bytes)
    return path

# -----------------------------------------------------------------------------
# Interfaz
# -----------------------------------------------------------------------------

def login_panel() -> bool:
    st.title(APP_TITLE)
    st.caption(f"Versión {APP_VERSION} · Streamlit + SQLite · exportación Excel anonimizada")
    if get_salt() == DEFAULT_SALT:
        st.warning("Antes de usar en producción configure EMB_RESEARCH_SALT en .streamlit/secrets.toml.")

    with st.form("login_form"):
        username = st.text_input("Usuario")
        password = st.text_input("Contraseña", type="password")
        submitted = st.form_submit_button("Ingresar")
    if submitted:
        user = get_user(username)
        if user and user["active"] and verify_password(password, user["password_hash"]):
            st.session_state["auth"] = {"username": username, "role": user["role"]}
            audit(username, "LOGIN")
            st.rerun()
        else:
            st.error("Usuario o contraseña incorrectos.")
    with st.expander("Primer ingreso / seguridad"):
        st.markdown(
            """
            - Usuario inicial por defecto: `admin` / `admin123` si no configuró secretos.
            - En producción cambie `EMB_ADMIN_PASSWORD` y `EMB_RESEARCH_SALT`.
            - El exportador no incluye DNI, apellido, nombre, domicilio ni teléfono salvo decisión explícita del administrador.
            """
        )
    return False


def sidebar_menu() -> str:
    auth = st.session_state.get("auth", {})
    st.sidebar.title("EMBARAZADAS")
    st.sidebar.caption(f"Usuario: {auth.get('username')} · Rol: {auth.get('role')}")
    pages = [
        "Dashboard",
        "Importar base existente",
        "Carga / edición por secciones",
        "Buscar paciente",
        "Exportar Excel / repositorio",
        "Diccionario de variables",
    ]
    if auth.get("role") == "admin":
        pages.append("Administración")
    choice = st.sidebar.radio("Módulos", pages)
    if st.sidebar.button("Cerrar sesión"):
        audit(auth.get("username", ""), "LOGOUT")
        st.session_state.pop("auth", None)
        st.rerun()
    return choice


def page_dashboard(meta: Dict[str, Any]) -> None:
    st.header("Panel general de investigación")
    df = load_records_df()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Pacientes", len(df) if not df.empty else 0)
    if not df.empty:
        event_key = find_key(meta, "EVENTO1")
        pe_count = int((df.get(event_key, pd.Series(dtype=str)) == "S").sum()) if event_key else 0
        c2.metric("Eventos PE/eclampsia/HELLP", pe_count)
        c3.metric("Última actualización", str(df["updated_at"].max())[:10] if "updated_at" in df else "-")
        c4.metric("Variables del diccionario", meta.get("field_count", 0))

        st.subheader("Completitud por módulo")
        sections = fields_by_section(meta, include_calculated=False)
        rows = []
        for sec, flist in sections.items():
            keys = [f["key"] for f in flist if f["key"] in df.columns]
            if not keys:
                pct = 0
            else:
                pct = 100 * df[keys].notna().sum().sum() / (len(df) * len(keys))
            rows.append({"Sección": sec, "Completitud %": round(pct, 1), "Variables": len(keys)})
        comp = pd.DataFrame(rows).sort_values("Completitud %", ascending=False)
        st.dataframe(comp, use_container_width=True, hide_index=True)
        st.bar_chart(comp.set_index("Sección")["Completitud %"])
    else:
        st.info("Todavía no hay registros. Importe una base desde FileMaker/Excel o cargue un caso nuevo.")


def page_import(meta: Dict[str, Any]) -> None:
    st.header("Importar base existente")
    st.markdown(
        "Suba un `.xlsx` o `.csv` exportado desde FileMaker. La app mapeará columnas del diccionario original a claves internas reproducibles."
    )
    uploaded = st.file_uploader("Archivo de datos ya cargados", type=["xlsx", "xls", "csv"])
    if uploaded:
        try:
            raw = read_uploaded_table(uploaded)
            mapped, mapping, not_mapped = map_import_dataframe(raw, meta)
        except Exception as exc:
            st.error(f"No se pudo leer el archivo: {exc}")
            return
        c1, c2, c3 = st.columns(3)
        c1.metric("Filas detectadas", len(raw))
        c2.metric("Columnas mapeadas", len(mapping))
        c3.metric("Columnas no mapeadas", len(not_mapped))
        st.subheader("Vista previa mapeada")
        st.dataframe(mapped.head(25), use_container_width=True)
        if not_mapped:
            with st.expander("Columnas no mapeadas"):
                st.write(not_mapped[:200])
        dry = st.checkbox("Solo probar importación, no guardar", value=True)
        if st.button("Importar a repositorio SQLite", type="primary"):
            if dry:
                st.warning("Desactive 'Solo probar importación' para guardar.")
            else:
                inserted, skipped = import_dataframe_to_db(mapped, meta, st.session_state["auth"]["username"])
                st.success(f"Importación completada: {inserted} registros guardados, {skipped} filas vacías omitidas.")


def patient_selector() -> Optional[str]:
    patients = list_patients()
    if patients.empty:
        return None
    label_map = {
        f"{r.patient_uid} · iniciales {r.initials or '-'} · DNI ****{r.dni_last4 or '----'} · act. {str(r.updated_at)[:10]}": r.patient_uid
        for r in patients.itertuples()
    }
    selected_label = st.selectbox("Seleccionar paciente existente", ["Nuevo registro"] + list(label_map.keys()))
    return None if selected_label == "Nuevo registro" else label_map[selected_label]


def render_input_for_field(f: Dict[str, Any], value: Any) -> Any:
    label = f["label"]
    ftype = f.get("field_type", "Texto")
    help_text = f"Tipo: {ftype} · Sección: {f.get('section')}"
    if f.get("formula_or_option") and f.get("formula_or_option") != "Indexados":
        help_text += f" · Nota: {f.get('formula_or_option')[:180]}"
    if f.get("is_calculated"):
        return st.text_input(label, value="" if value is None else str(value), disabled=True, help=help_text)
    if ftype == "Fecha":
        return st.text_input(label + " (AAAA-MM-DD)", value="" if value is None else str(value), help=help_text)
    if ftype == "Numérico":
        return st.text_input(label + " (numérico)", value="" if value is None else str(value), help=help_text)
    return st.text_input(label, value="" if value is None else str(value), help=help_text)


def page_edit(meta: Dict[str, Any]) -> None:
    st.header("Carga / edición por secciones")
    st.caption("La estructura replica los módulos principales observados: ingreso, semanas 14/20/30, nacimiento y puerperio.")
    selected_uid = patient_selector()
    existing = load_patient(selected_uid) if selected_uid else {}
    sections = fields_by_section(meta, include_calculated=True)
    section = st.selectbox("Sección de carga", SECTION_ORDER, index=0)
    flist = sections.get(section, [])

    st.info("Para proteger la base de investigación, el DNI completo se transforma en hash y no se exporta por defecto.")
    with st.form(f"form_{section}"):
        cols_top = st.columns(3)
        manual_uid = None
        if not selected_uid:
            manual_uid = cols_top[0].text_input("Código de paciente manual opcional", placeholder="Si se deja vacío se genera por DNI/id")
        else:
            cols_top[0].text_input("Código de paciente", value=selected_uid, disabled=True)
        cols_top[1].write("")
        cols_top[2].write("")

        data = dict(existing)
        # Mostrar identificadores mínimos siempre al inicio para poder crear/ubicar caso.
        id_keys = [find_key(meta, x) for x in ["DNI", "Apellido", "Nombre", "Edad", "RIESGO DE EMBARAZO"]]
        id_keys = [k for k in id_keys if k]
        id_fields = [field_by_key(meta)[k] for k in id_keys]
        st.subheader("Identificación clínica local / riesgo")
        for row_start in range(0, len(id_fields), 3):
            cols = st.columns(3)
            for col, f in zip(cols, id_fields[row_start : row_start + 3]):
                with col:
                    data[f["key"]] = render_input_for_field(f, existing.get(f["key"]))

        st.subheader(section)
        editable = [f for f in flist if f["key"] not in id_keys]
        for row_start in range(0, len(editable), 2):
            cols = st.columns(2)
            for col, f in zip(cols, editable[row_start : row_start + 2]):
                with col:
                    data[f["key"]] = render_input_for_field(f, existing.get(f["key"]))
        saved = st.form_submit_button("Guardar registro", type="primary")
    if saved:
        if selected_uid:
            uid = selected_uid
        elif manual_uid and manual_uid.strip():
            uid = manual_uid.strip()
        else:
            uid = patient_uid_from_row(data, meta)
        save_patient_record(uid, data, meta, st.session_state["auth"]["username"])
        st.success(f"Registro guardado: {uid}")


def page_search(meta: Dict[str, Any]) -> None:
    st.header("Buscar paciente / revisar registro")
    q = st.text_input("Buscar por código, últimos 4 dígitos del DNI o iniciales")
    patients = list_patients()
    if q:
        qn = q.lower().strip()
        patients = patients[
            patients.apply(lambda r: qn in str(r.get("patient_uid", "")).lower() or qn in str(r.get("dni_last4", "")).lower() or qn in str(r.get("initials", "")).lower(), axis=1)
        ]
    st.dataframe(patients, use_container_width=True, hide_index=True)
    if not patients.empty:
        uid = st.selectbox("Abrir registro", patients["patient_uid"].tolist())
        data = load_patient(uid)
        if data:
            labels = source_label_by_key(meta)
            view = pd.DataFrame(
                [{"variable": labels.get(k, k), "clave": k, "valor": v} for k, v in data.items() if v not in [None, ""]]
            )
            st.dataframe(view, use_container_width=True, hide_index=True)


def page_export(meta: Dict[str, Any]) -> None:
    st.header("Exportar Excel / repositorio seguro")
    st.markdown("Genere un Excel con una hoja por semana o módulo. El archivo queda anonimizado por defecto.")
    available_sections = [s for s in SECTION_ORDER if fields_by_section(meta).get(s)]
    sections = st.multiselect("Secciones a exportar", available_sections, default=["Ingreso / Antecedentes", "Semana 14", "Semana 20", "Semana 30", "Nacimiento / Evento"])
    role = st.session_state["auth"].get("role")
    include_pii = False
    if role == "admin":
        include_pii = st.checkbox("Incluir identificadores mínimos disponibles (últimos 4 DNI/iniciales). No exporta DNI completo.", value=False)
    if st.button("Preparar Excel", type="primary"):
        sheets = export_dataframe(meta, sections, include_pii=include_pii)
        if not sheets:
            st.warning("No hay datos para exportar.")
            return
        excel_bytes = build_excel_bytes(sheets)
        filename = f"embarazadas_export_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        st.download_button("Descargar Excel", data=excel_bytes, file_name=filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        if role == "admin":
            path = save_secure_export(excel_bytes, "semanas")
            audit(st.session_state["auth"]["username"], "EXPORT_EXCEL", detail=str(path))
            st.success(f"Copia guardada en repositorio local seguro: {path}")

    st.subheader("Exportación por semana calendario de actualización")
    df = load_records_df()
    if df.empty or "updated_at" not in df.columns:
        st.info("Sin registros para dividir por semana calendario.")
    else:
        tmp = df[["patient_uid", "updated_at"]].copy()
        tmp["semana_calendario"] = pd.to_datetime(tmp["updated_at"], errors="coerce").dt.strftime("%G-W%V")
        weeks = sorted(tmp["semana_calendario"].dropna().unique().tolist(), reverse=True)
        selected_week = st.selectbox("Semana calendario", weeks) if weeks else None
        if selected_week and st.button("Exportar pacientes actualizados en esa semana"):
            all_sheets = export_dataframe(meta, sections or available_sections[:5], include_pii=include_pii)
            filtered_sheets = {}
            week_uids = tmp.loc[tmp["semana_calendario"] == selected_week, "patient_uid"].tolist()
            for name, sdf in all_sheets.items():
                if "patient_uid" in sdf.columns:
                    filtered_sheets[name] = sdf[sdf["patient_uid"].isin(week_uids)]
            excel_bytes = build_excel_bytes(filtered_sheets)
            st.download_button("Descargar Excel semanal", data=excel_bytes, file_name=f"embarazadas_{selected_week}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def page_dictionary(meta: Dict[str, Any]) -> None:
    st.header("Diccionario de variables")
    st.caption(f"{meta.get('field_count')} campos provenientes de {meta.get('source')}")
    df = pd.DataFrame(meta["fields"])
    sec = st.multiselect("Filtrar sección", SECTION_ORDER, default=[])
    if sec:
        df = df[df["section"].isin(sec)]
    st.dataframe(df[["source_name", "field_type", "section", "is_calculated", "formula_or_option"]], use_container_width=True, hide_index=True)
    st.download_button("Descargar diccionario JSON", data=json.dumps(meta, ensure_ascii=False, indent=2), file_name="variables_embarazadas.json", mime="application/json")
    st.download_button("Descargar diccionario CSV", data=df.to_csv(index=False).encode("utf-8-sig"), file_name="diccionario_variables.csv", mime="text/csv")


def page_admin(meta: Dict[str, Any]) -> None:
    st.header("Administración")
    if st.session_state["auth"].get("role") != "admin":
        st.error("Solo administrador.")
        return
    tab1, tab2, tab3 = st.tabs(["Usuarios", "Auditoría", "Backups"])
    with tab1:
        st.subheader("Crear/actualizar usuario")
        with st.form("new_user"):
            username = st.text_input("Usuario nuevo")
            password = st.text_input("Contraseña", type="password")
            role = st.selectbox("Rol", ["data_entry", "investigador", "admin"])
            submitted = st.form_submit_button("Guardar usuario")
        if submitted and username and password:
            create_user(username, password, role)
            audit(st.session_state["auth"]["username"], "CREATE_USER", detail=username)
            st.success("Usuario guardado.")
        con = connect()
        users = pd.read_sql_query("SELECT username, role, active, created_at FROM users ORDER BY username", con)
        con.close()
        st.dataframe(users, use_container_width=True, hide_index=True)
    with tab2:
        con = connect()
        log = pd.read_sql_query("SELECT ts, username, action, patient_uid, detail FROM audit_log ORDER BY id DESC LIMIT 500", con)
        con.close()
        st.dataframe(log, use_container_width=True, hide_index=True)
    with tab3:
        st.write(f"Base SQLite: `{DB_PATH}`")
        if DB_PATH.exists():
            st.download_button("Descargar backup SQLite", data=DB_PATH.read_bytes(), file_name=f"embarazadas_backup_{datetime.now().strftime('%Y%m%d_%H%M')}.sqlite3")
        if st.button("Crear copia local de respaldo"):
            backup_dir = DATA_DIR / "backups"
            backup_dir.mkdir(parents=True, exist_ok=True)
            dst = backup_dir / f"backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.sqlite3"
            shutil.copy2(DB_PATH, dst)
            audit(st.session_state["auth"]["username"], "BACKUP_DB", detail=str(dst))
            st.success(f"Backup creado: {dst}")


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="🤰", layout="wide")
    init_db()
    meta = load_metadata()
    if "auth" not in st.session_state:
        login_panel()
        return
    choice = sidebar_menu()
    if choice == "Dashboard":
        page_dashboard(meta)
    elif choice == "Importar base existente":
        page_import(meta)
    elif choice == "Carga / edición por secciones":
        page_edit(meta)
    elif choice == "Buscar paciente":
        page_search(meta)
    elif choice == "Exportar Excel / repositorio":
        page_export(meta)
    elif choice == "Diccionario de variables":
        page_dictionary(meta)
    elif choice == "Administración":
        page_admin(meta)


if __name__ == "__main__":
    main()
