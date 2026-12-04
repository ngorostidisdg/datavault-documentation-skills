import argparse
import json
import os
import re
import tempfile
import numpy as np
from functools import lru_cache
from datetime import date, datetime
import pandas as pd
from sqlglot import parse_one, exp
from snowflake.snowpark import Session
from openpyxl.utils import get_column_letter
from openpyxl.styles import (
    Font, PatternFill, Border, Side, Alignment
)

def read_json(json_path):
    with open(json_path, "r") as f:
        return json.load(f)


def snowflake_session(config_path, database="CAP_PRO"):
    """Sesion con tu usuario de Snowflake de config/snw_user.json (SSO, externalbrowser) y sus roles secundarios."""
    c = read_json(config_path)
    c["database"] = database
    s = Session.builder.configs(c).create()
    # Some schemas (CAP_STA, Jira) may only be readable through secondary roles
    s.sql("USE SECONDARY ROLES ALL").collect()
    s.sql(f"USE WAREHOUSE {c['warehouse']}").collect()
    return s


parser = argparse.ArgumentParser(
    description="Lineage DM -> DWH -> ODS -> STA de una tabla CAP_DM y Excel de documentacion."
)
parser.add_argument("--table", required=True, help="Entidad sin prefijo/sufijo, p. ej. AAD_GROUP")
parser.add_argument("--target-table", help="Tabla DM a documentar (por defecto CAP_DM_<TABLE>_TMP)")
parser.add_argument("--domain", default="Domain", help="Data Domain de la cabecera del Excel")
parser.add_argument("--created-by", default="Nicolas Gorostidi", help="Created by de la cabecera del Excel")
parser.add_argument("--config", default=os.path.join("config", "snw_user.json"),
                    help="Cuenta de Snowflake (usuario y SSO)")
parser.add_argument("--view", help="Vista CAP_DM de la entidad (por defecto la vista sobre la tabla DM)")
parser.add_argument("--output-dir", default="out", help="Carpeta del Excel")
parser.add_argument("--database", default="CAP_PRO",
                    help="Base de datos que se documenta (CAP_PRO por defecto; CAP_DEV para entidades aun en desarrollo)")
args = parser.parse_args()

time_initial = datetime.now()

# 1. Connect to Snowflake Session (tu usuario, SSO)
DB = args.database.strip().upper()
session = snowflake_session(args.config, DB)

table_name = args.table.strip().upper()
target_table_name = (args.target_table or f"CAP_DM_{table_name}_TMP").strip().upper()
os.makedirs(args.output_dir, exist_ok=True)


def find_dm_view(target_table, entity):
    """Vista CAP_DM cuyo FROM principal es la tabla DM (CAP_DM_AAD_GROUP_TMP -> GROUP_AAD); si no hay, la entidad."""
    rows = session.sql(
        f"SELECT VIEW_DEFINITION FROM {DB}.CAP_TECH.DDL_VIEWS WHERE VIEW_DEFINITION ILIKE '%{target_table}%' "
        f"UNION SELECT VIEW_DEFINITION FROM {DB}.INFORMATION_SCHEMA.VIEWS "
        f"WHERE TABLE_SCHEMA = 'CAP_DM' AND VIEW_DEFINITION ILIKE '%{target_table}%'"
    ).collect()
    views = set()
    for (ddl,) in rows:
        head = re.match(r'(?is)^\s*create\b.*?\bview\s+(?:"?\w+"?\.)?"?CAP_DM"?\."?(\w+)', ddl or "")
        if head and re.search(rf"(?i)\bFROM\s+(?:\w+\.)?(?:CAP_DM\.)?{target_table}\b", ddl):
            views.add(head.group(1).upper())
    if entity in views or not views:
        return entity
    if len(views) > 1:
        print(f"[WARN] Varias vistas CAP_DM sobre {target_table}: {sorted(views)}; usa --view para elegir.")
    return sorted(views)[0]


view_name = (args.view or find_dm_view(target_table_name, table_name)).strip().upper()

# ---------------------------------------------------------------------------
# CONFIG: tabla con los DDL de las vistas.
# !! AJUSTA los nombres de columna a los reales de CAP_TECH.DDLVIEWS !!
# ---------------------------------------------------------------------------
VIEW_DDL_TABLE = f"{DB}.CAP_TECH.DDL_VIEWS"   # copia periodica: las vistas recientes, en INFORMATION_SCHEMA.VIEWS
VIEW_NAME_COL = "TABLE_NAME"       # nombre de la vista (único entre esquemas)
VIEW_DDL_COL = "VIEW_DEFINITION"   # CREATE [OR REPLACE] VIEW ... AS SELECT ...

MAX_HOPS = 20

# Cualquier tabla CAP_DM_DICTIONARY, CAP_DM_DICTIONARY_TMP, CAP_DM_DICTIONARY_BE_TMP,
# CAP_DM_DICTIONARY_ENERGY_TMP, CAP_DM_DICTIONARY_AGORA_TMP, ...
DICTIONARY_TABLE_RE = re.compile(r"^CAP_DM_DICTIONAR(?:Y|IES)(?:_|$)", re.IGNORECASE)

# ---------------------------------------------------------------------------
# CONFIG: CODE_SETs que NO estan en CAP_TECH_DIM_DICTIONARIES. Se buscan, por
# orden, en estas tablas STA de SAP; la primera que lo contenga es la tabla STA
# de origen. El esquema se resuelve solo desde INFORMATION_SCHEMA.
# ---------------------------------------------------------------------------
STA_SELECT_OPTIONS_TABLES = [
    "CAP_STA_SAP_SC_SELECT_OPTIONS_V3_MASTER",
    "CAP_STA_SAP_SC_SELECT_OPTIONS_V3_TRANSLATE",
    "CAP_STA_SAP_SC_SELECT_OPTIONS_V2",
]
# Columnas donde es probable que viva el CODE_SET (se prueban primero, en una
# sola consulta). Si no hay match, se prueban el resto de columnas de texto.
# !! AJUSTA/AMPLIA esta lista a los nombres reales de las tablas STA !!
STA_CODE_SET_COLUMN_HINTS = (
    "CODE_SET", "CODESET", "DS_CODE_SET", "CD_CODE_SET", "SELECT_OPTION",
    "SELECTOPTION", "OPTION_NAME", "NAME", "DS_NAME", "FIELDNAME",
    "FIELD_NAME", "FIELD", "SELNAME", "PARAM_NAME",
)
# Que se escribe en sta_column cuando el CODE_SET sale de estas tablas STA:
#   "CODE_SET" -> el propio CODE_SET (p. ej. siteSurveyWillBeNeeded)
#   "COLUMN"   -> el nombre de la columna STA donde se ha encontrado
STA_FIELD_MODE = "CODE_SET"
_TEXT_TYPES = {"TEXT", "VARCHAR", "CHAR", "STRING", "CHARACTER"}

# ---------------------------------------------------------------------------
# CONFIG: diccionario manual (Excel). LOAD_DICTIONARY_CAP carga en cada
# CAP_DM_DICTIONARY_<PROYECTO>_TMP lo de CAP_TECH_DIM_DICTIONARIES y, ademas,
# todo lo que hay en esta tabla (por ENTITY + CODE_SET). Un CODE_SET que no
# esta en DIM_DICTIONARIES pero si aqui tiene como origen el Excel.
# ---------------------------------------------------------------------------
XLS_DICTIONARY_TABLE = f"{DB}.CAP_STA.CAP_STA_XLS_DICTIONARY"

# Tablas que son origen aunque no esten en CAP_STA: Excels manuales cargados
# directamente en CAP_TECH (p. ej. CAP_TECH_XLS_COUNTRY -> CAP_DWH_S_COUNTRY).
ORIGIN_TABLE_RE = re.compile(r"CAP_STA|^CAP_TECH_XLS_", re.IGNORECASE)

# EXCEPCIONES manuales de carga: tablas sin definicion en master/DDLVIEWS ni
# AUDIT_RECORD_SOURCE util -> tabla de la que se cargan (con la misma columna).
# Desde ahi se sigue el trazado normal hasta su STA.
TABLE_SOURCE_OVERRIDES = {
    "CAP_DWH_S_REGION": "CAP_ODS_SAP_T005U",
    "CAP_DWH_S_SUPRAREGION": "CAP_ODS_SAP_ZRECADDRCOMAUTT",
}

# Columnas de auditoria: LOAD_JOB / RECORD_SOURCE se trazan hasta la STA de la
# que viene la tabla (si el SQL las pone como literal, se salta a su tabla
# fuente); LAST_SEEN_DATE es siempre de la ETL.
AUDIT_TRACED_COLUMNS = {"AUDIT_LOAD_JOB", "AUDIT_RECORD_SOURCE"}
AUDIT_ETL_COLUMNS = {"AUDIT_LAST_SEEN_DATE"}

# ---------------------------------------------------------------------------
# CONFIG: "S1 System" del Excel final.
# Por defecto sale del ID_PROJECT de la fila de CAP_TECH_ETL_JOB_MASTER cuyo
# DS_TARGET_TABLE es target_table_name:
#   ID_PROJECT en S1_SYSTEM_HANA_PROJECTS -> "HANA Pro"
#   ID_PROJECT en S1_SYSTEM_C3P_PROJECTS  -> "C3P"
#   cualquier otro                        -> el propio ID_PROJECT
# ---------------------------------------------------------------------------
S1_SYSTEM_HANA_PROJECTS = {"AGORA", "LIM"}
S1_SYSTEM_C3P_PROJECTS = {"BE", "ENERGY", "FINANCE", "GLOBAL"}

# EXCEPCIONES manuales: {texto: S1 System}. Si el nombre de la tabla STA de la
# fila (sin distinguir mayusculas) CONTIENE el texto, se usa ese S1 System y se
# ignora el ID_PROJECT. Gana la primera clave que coincida (orden del dict).
# Para una tabla concreta, usa su nombre completo, p. ej.
#   "CAP_STA_SDESK_TICKETS": "sdesk"
S1_SYSTEM_EXCEPTIONS = {
    "sdesk": "sdesk",
    "_XLS_": "XLS",   # Excels manuales (CAP_STA_XLS_*, CAP_TECH_XLS_*)
}


# ---------------------------------------------------------------------------
# Utilidades de nombres / parseo
# ---------------------------------------------------------------------------
def sanitize_table_name(raw_table_str):
    """Clean raw table strings down to pure table names without aliases, functions, or schema."""
    if not raw_table_str or not isinstance(raw_table_str, str):
        return None
    clean_str = raw_table_str.strip()

    clean_str = re.sub(r"^[^A-Za-z0-9_]+", "", clean_str)

    if clean_str.startswith("(") or "SELECT " in clean_str.upper():
        match = re.search(r"\bFROM\s+([A-Za-z0-9_.]+)", clean_str, re.IGNORECASE)
        if match:
            clean_str = match.group(1)
        else:
            return None

    clean_str = re.split(r"\s+[aA][sS]\s+|\s+", clean_str)[0]
    clean_str = clean_str.split(".")[-1].strip()

    if (
        clean_str.upper() in ["TABLES", "COLUMNS", "SCHEMATA"]
        or "INFORMATION_SCHEMA" in clean_str.upper()
    ):
        return None

    if re.match(r"^[A-Za-z0-9_]+$", clean_str):
        return clean_str
    return None


def is_dictionary_table(raw_name):
    """True para cualquier CAP_DM_DICTIONARY[_<ALGO>][_TMP] (con o sin esquema)."""
    clean = sanitize_table_name(raw_name) if isinstance(raw_name, str) else None
    return bool(clean and DICTIONARY_TABLE_RE.match(clean))


@lru_cache(maxsize=None)
def parse_sql(sql_text):
    """
    Parsea tanto un INSERT/SELECT del master como el DDL de una vista.
    Si es un CREATE [OR REPLACE] VIEW ... AS <select>, se descarta la cabecera
    y se parsea solo el cuerpo. Cacheado: el AST solo se lee, nunca se modifica.
    """
    text = sql_text.strip().rstrip(";")
    m = re.match(
        r"(?is)^\s*create\b.*?\bview\b.*?\bas\b\s*(?=\(?\s*(?:with|select)\b)",
        text,
    )
    if m:
        text = text[m.end():]
    return parse_one(text, read="snowflake")


def extract_primary_select(parsed_ast):
    if isinstance(parsed_ast, exp.Create):
        parsed_ast = parsed_ast.expression or parsed_ast

    if isinstance(parsed_ast, exp.Insert):
        body = parsed_ast.expression
        if isinstance(body, exp.Select):
            return body

    if isinstance(parsed_ast, exp.Select):
        return parsed_ast

    for select_node in parsed_ast.find_all(exp.Select):
        parent = select_node.parent
        is_cte_child = False
        while parent:
            if isinstance(parent, exp.CTE):
                is_cte_child = True
                break
            parent = parent.parent

        if not is_cte_child:
            return select_node

    return None


def strip_table_alias_prefix(sql_expr_str):
    """Strips table alias prefixes like 'V.' or 'C.' from SQL expressions."""
    if not sql_expr_str:
        return sql_expr_str
    return re.sub(r"\b[A-Za-z0-9_]+\.([A-Za-z0-9_]+)\b", r"\1", sql_expr_str)


# ---------------------------------------------------------------------------
# Acceso a metadatos: master de ETLs, DDL de vistas y columnas físicas
# ---------------------------------------------------------------------------
def get_etl_query_from_master(target_table, fuzzy=True):
    clean_target = sanitize_table_name(target_table)
    if not clean_target:
        return None, None

    # Los diccionarios CAP_DM_DICTIONARY_* nunca deben resolverse por fuzzy match:
    # '%CAP_DM_DICTIONARY%' mezclaría BE / ENERGY / AGORA entre sí.
    if is_dictionary_table(clean_target):
        fuzzy = False

    fuzzy_clause = f"OR DS_TARGET_TABLE ILIKE '%{clean_target}%'" if fuzzy else ""

    # PARCHE 4: se admite DS_TARGET_TABLE con esquema (CAP_ODS.CAP_ODS_X)
    query = f"""
        SELECT DS_TARGET_TABLE, DS_INSERT_QUERY 
        FROM {DB}.CAP_TECH.CAP_TECH_ETL_JOB_MASTER 
        WHERE DS_TARGET_TABLE ILIKE '{clean_target}'
           OR DS_TARGET_TABLE ILIKE '%.{clean_target}'
           OR DS_TARGET_TABLE ILIKE '{clean_target}_TMP'
           OR DS_TARGET_TABLE ILIKE '%.{clean_target}_TMP'
           {fuzzy_clause}
        ORDER BY CASE 
            WHEN DS_TARGET_TABLE ILIKE '{clean_target}' 
              OR DS_TARGET_TABLE ILIKE '%.{clean_target}' THEN 1 
            WHEN DS_TARGET_TABLE ILIKE '{clean_target}_TMP'
              OR DS_TARGET_TABLE ILIKE '%.{clean_target}_TMP' THEN 2 
            ELSE 3 
        END
        LIMIT 1
    """
    try:
        res = session.sql(query).collect()
        if res and res[0][1]:
            return res[0][0], res[0][1]
    except Exception as e:
        print(f"Error querying Master for {clean_target}: {e}")

    return clean_target, None


@lru_cache(maxsize=None)
def get_view_ddl(view_name):
    """Busca el DDL de una vista en CAP_TECH.DDLVIEWS (nombre exacto, con o sin esquema) o en INFORMATION_SCHEMA.VIEWS."""
    clean = sanitize_table_name(view_name)
    if not clean:
        return None

    query = f"""
        SELECT {VIEW_DDL_COL}
        FROM {VIEW_DDL_TABLE}
        WHERE UPPER({VIEW_NAME_COL}) = UPPER('{clean}')
        LIMIT 1
    """
    try:
        res = session.sql(query).collect()
        if res and res[0][0]:
            return res[0][0]
    except Exception as e:
        print(f"Error querying DDLVIEWS for {clean}: {e}")
    # Vistas creadas despues de la ultima copia de DDL_VIEWS (entidades nuevas en desarrollo)
    try:
        res = session.sql(
            f"SELECT VIEW_DEFINITION FROM {DB}.INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = UPPER('{clean}') LIMIT 1"
        ).collect()
        if res and res[0][0]:
            return res[0][0]
    except Exception as e:
        print(f"Error querying INFORMATION_SCHEMA.VIEWS for {clean}: {e}")
    return None


@lru_cache(maxsize=None)
def get_physical_columns(table):
    """PARCHE 1: columnas de una tabla/vista física (INFORMATION_SCHEMA), o None."""
    clean = sanitize_table_name(table)
    if not clean:
        return None
    q = f"""
        SELECT UPPER(COLUMN_NAME)
        FROM {DB}.INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_NAME ILIKE '{clean}'
    """
    try:
        rows = session.sql(q).collect()
        return frozenset(r[0] for r in rows) or None
    except Exception as e:
        print(f"Error leyendo columnas de {clean}: {e}")
        return None


@lru_cache(maxsize=None)
def _table_schema(table):
    """Esquema de una tabla en la base de datos documentada; si esta en varios, el de su capa (CAP_DWH_X -> CAP_DWH)."""
    clean = sanitize_table_name(table)
    if not clean:
        return None
    q = f"""
        SELECT TABLE_SCHEMA
        FROM {DB}.INFORMATION_SCHEMA.TABLES
        WHERE TABLE_NAME = UPPER('{clean}')
        ORDER BY CASE WHEN STARTSWITH(UPPER('{clean}'), TABLE_SCHEMA || '_') THEN 0 ELSE 1 END, TABLE_SCHEMA
        LIMIT 1
    """
    try:
        res = session.sql(q).collect()
        return res[0][0] if res else None
    except Exception as e:
        print(f"Error leyendo el esquema de {clean}: {e}")
        return None


@lru_cache(maxsize=None)
def get_record_source(table, column):
    """
    Tablas cargadas fuera del master (jobs/procedures): la fuente es el
    AUDIT_RECORD_SOURCE de sus filas. Devuelve la unica tabla fuente que expone
    la columna, o None. P. ej. CAP_DWH_S_COUNTRY -> CAP_TECH_XLS_COUNTRY.
    Admite valores sin el prefijo CAP_ (CAP_DWH_S_SITE -> 'ODS_SAP_SITE_R3').
    """
    clean = sanitize_table_name(table)
    cols = get_physical_columns(clean) if clean else None
    if not cols or "AUDIT_RECORD_SOURCE" not in cols:
        return None
    schema = _table_schema(clean)
    if not schema:
        return None
    try:
        rows = session.sql(
            f"SELECT DISTINCT AUDIT_RECORD_SOURCE FROM {DB}.{schema}.{clean} LIMIT 50"
        ).collect()
    except Exception as e:
        print(f"Error leyendo AUDIT_RECORD_SOURCE de {clean}: {e}")
        return None

    candidates = set()
    for r in rows:
        src = sanitize_table_name(r[0]) if r[0] else None
        if not src:
            continue
        for name in (src, f"CAP_{src}"):
            if name.upper() == clean.upper():
                continue
            src_cols = get_physical_columns(name)
            if src_cols and column.upper() in src_cols:
                candidates.add(name.upper())
                break
    if len(candidates) == 1:
        return candidates.pop()
    if candidates:
        print(f"[WARN] {clean}.{column}: varias fuentes en AUDIT_RECORD_SOURCE {sorted(candidates)}")
    return None


@lru_cache(maxsize=None)
def get_definition(table):
    """
    Devuelve (kind, sql) para una tabla/vista:
      1) Master con match exacto  -> 'TABLE'
      2) DDLVIEWS                 -> 'VIEW'
      3) Master con match fuzzy   -> 'TABLE_FUZZY' (último recurso)
    El match fuzzy va el último a propósito: con '%nombre%' una vista podía
    "robar" el resultado de otra tabla cuyo nombre la contenía.
    Los CAP_DM_DICTIONARY_* no se trazan por aquí: se resuelven siempre contra
    CAP_TECH_DIM_DICTIONARIES.
    """
    if is_dictionary_table(table):
        return None, None

    _, sql = get_etl_query_from_master(table, fuzzy=False)
    if sql:
        return "TABLE", sql

    ddl = get_view_ddl(table)
    if ddl:
        return "VIEW", ddl

    _, sql = get_etl_query_from_master(table, fuzzy=True)
    if sql:
        return "TABLE_FUZZY", sql

    return None, None


# ---------------------------------------------------------------------------
# Resolución de diccionarios
# ---------------------------------------------------------------------------
def _literal_value(node):
    """Valor de un literal SQL ('X' o 123) o None."""
    if isinstance(node, exp.Paren):
        node = node.this
    if isinstance(node, exp.Literal):
        return str(node.this).strip("'\"")
    return None


def find_dictionary_table_for_alias(parsed_ast, clean_alias):
    """
    Busca en el AST una tabla física CAP_DM_DICTIONARY[_BE|_ENERGY|_AGORA|...][_TMP]
    cuyo alias (o nombre, si no tiene alias) sea clean_alias.
    """
    for t in parsed_ast.find_all(exp.Table):
        t_alias = (t.alias or t.name or "").upper()
        if t_alias == clean_alias and is_dictionary_table(t.name):
            return t
    return None


_WRAPPERS = (exp.Paren, exp.Upper, exp.Lower, exp.Trim, exp.Cast)


def _unwrap(node):
    """Quita Paren / UPPER / LOWER / TRIM / CAST alrededor de una columna o literal."""
    while isinstance(node, _WRAPPERS):
        node = node.this
    return node


def _is_code_set_col(node):
    node = _unwrap(node)
    return isinstance(node, exp.Column) and node.name.upper().endswith("CODE_SET")


def _code_set_from_scope(scope, clean_alias, require_qualifier):
    """Busca <alias>.CODE_SET = 'X' / 'X' = CODE_SET / CODE_SET IN ('X') en un SELECT."""
    for eq in scope.find_all(exp.EQ):
        for col_side, val_side in ((eq.this, eq.expression), (eq.expression, eq.this)):
            if not _is_code_set_col(col_side):
                continue
            q = (_unwrap(col_side).table or "").upper()
            if require_qualifier and q != clean_alias:
                continue
            if not require_qualifier and q:
                continue
            val = _literal_value(_unwrap(val_side))
            if val:
                return val

    for in_node in scope.find_all(exp.In):
        if not _is_code_set_col(in_node.this):
            continue
        q = (_unwrap(in_node.this).table or "").upper()
        if require_qualifier and q != clean_alias:
            continue
        if not require_qualifier and q:
            continue
        vals = [_literal_value(_unwrap(v)) for v in in_node.expressions]
        vals = [v for v in vals if v]
        if len(vals) == 1:
            return vals[0]
    return None


def extract_code_set_for_table(table_node, clean_alias):
    """
    Extrae el CODE_SET con el que se filtra la tabla diccionario, mirando el
    ON del JOIN / WHERE del SELECT que la contiene y, si no aparece, los SELECT
    que la envuelven (p. ej. el JOIN al diccionario esta en una CTE y el filtro
    en el SELECT exterior). Admite UPPER/TRIM/CAST alrededor de la columna.
    Primero condiciones calificadas con el alias; luego sin calificar.
    """
    scopes = []
    node = table_node.find_ancestor(exp.Select)
    while node is not None:
        scopes.append(node)
        node = node.find_ancestor(exp.Select)
    if not scopes:
        scopes = [table_node.root()]

    for require_qualifier in (True, False):
        for scope in scopes:
            val = _code_set_from_scope(scope, clean_alias, require_qualifier)
            if val:
                return val
    return None


def _is_code_set_name(name):
    return name.upper().endswith("CODE_SET")


def _is_entity_name(name):
    return name.upper() == "ENTITY"


def _scope_conditions(select):
    """WHERE y ON de los JOIN de un SELECT (las condiciones propias de ese nivel)."""
    conds = []
    where = select.args.get("where")
    if where is not None:
        conds.append(where.this)
    for j in select.args.get("joins") or []:
        on = j.args.get("on")
        if on is not None:
            conds.append(on)
    return conds


def _match_filter(node, name_test, qualifier_ok):
    """Valores de <col> = 'X' / 'X' = <col> / <col> IN ('X', 'Y') si la columna cumple los tests."""
    if isinstance(node, exp.EQ):
        for col_side, val_side in ((node.this, node.expression), (node.expression, node.this)):
            col = _unwrap(col_side)
            if (
                isinstance(col, exp.Column)
                and name_test(col.name)
                and qualifier_ok((col.table or "").upper())
            ):
                val = _literal_value(_unwrap(val_side))
                if val:
                    return [val]
    elif isinstance(node, exp.In):
        col = _unwrap(node.this)
        if (
            isinstance(col, exp.Column)
            and name_test(col.name)
            and qualifier_ok((col.table or "").upper())
        ):
            vals = [_literal_value(_unwrap(v)) for v in node.expressions]
            return [v for v in vals if v]
    return []


def dict_filters_from_trail(trail):
    """
    (CODE_SET, ENTITIES) con los que se filtra el diccionario, buscados SOLO en
    los SELECT por los que pasa la columna (trail de resolve_origin) y solo en
    condiciones sobre la fuente elegida en cada nivel. Asi un DM con varios
    JOIN al diccionario (D1, D2...) no mezcla los CODE_SET entre ellos, y se
    recogen las ENTITY de la CTE (WITH DICT AS (... WHERE ENTITY='SITE' OR
    ENTITY='COUNTRY')) -> ('SITE', 'COUNTRY'). ENTITIES es una tupla (o None).
    """
    code_set = None
    entities = []
    for scope, alias in trail:
        single = len(_sources(scope)) == 1
        alias = (alias or "").upper()

        def qualifier_ok(q):
            return q == alias or (not q and single)

        for cond in _scope_conditions(scope):
            for node in cond.find_all(exp.EQ, exp.In):
                if node.find_ancestor(exp.Select) is not scope:
                    continue  # condicion de una subquery interna
                if not code_set:
                    vals = _match_filter(node, _is_code_set_name, qualifier_ok)
                    if len(vals) == 1:
                        code_set = vals[0]
                for v in _match_filter(node, _is_entity_name, qualifier_ok):
                    if v.upper() not in (e.upper() for e in entities):
                        entities.append(v)
    return code_set, (tuple(entities) or None)


def _dictionary_variant(dict_table):
    """CAP_DM_DICTIONARY_AGORA_TMP -> 'AGORA'; CAP_DM_DICTIONARY_TMP -> 'CAP' (ID_PROJECT)."""
    clean = sanitize_table_name(dict_table) if dict_table else None
    if not clean:
        return ""
    v = re.sub(r"^CAP_DM_DICTIONAR(?:Y|IES)_?", "", clean, flags=re.IGNORECASE)
    v = re.sub(r"^MULTILANGUAGE_?", "", v, flags=re.IGNORECASE)
    v = re.sub(r"_?TMP$", "", v, flags=re.IGNORECASE)
    return v.upper() or "CAP"


def _sql_str(value):
    return str(value).replace("'", "''")


def _entity_filter(entities):
    """AND UPPER(ENTITY) IN ('A', 'B') para una tupla de entidades (o '' si no hay)."""
    if not entities:
        return ""
    vals = ", ".join(f"UPPER('{_sql_str(e)}')" for e in entities)
    return f"AND UPPER(ENTITY) IN ({vals})"


@lru_cache(maxsize=None)
def _lookup_dim_dictionaries(code_set, dict_table=None, entities=None):
    """
    (ENTITY, CODE_SET) -> (DS_TABLE, DS_DIC) en CAP_TECH_DIM_DICTIONARIES.
    Con las ENTITY del filtro del DM la busqueda es exacta: es lo que hace
    LOAD_DICTIONARY_CAP. Sin ENTITY se intenta CODE_SET exacto y luego
    "contiene", prefiriendo la entidad de la tabla documentada.
    En ambos casos se prefieren las filas activas y del proyecto del
    diccionario (CAP_DM_DICTIONARY_AGORA_TMP -> ID_PROJECT = 'AGORA').
    """
    safe_code_set = _sql_str(code_set)
    project = _sql_str(_dictionary_variant(dict_table))
    project_order = f"CASE WHEN ID_PROJECT ILIKE '{project}' THEN 0 ELSE 1 END," if project else ""

    if entities:
        searches = [(safe_code_set, _entity_filter(entities), "")]
    else:
        safe_entity = _sql_str(table_name)
        entity_order = f"""
            CASE
                WHEN ENTITY ILIKE '{safe_entity}' THEN 1
                WHEN ENTITY ILIKE 'COUNTRY' THEN 2
                WHEN ENTITY IS NULL THEN 3
                ELSE 4
            END,"""
        searches = [(p, "", entity_order) for p in (safe_code_set, f"%{safe_code_set}%")]

    for pattern, entity_filter, entity_order in searches:
        dict_query = f"""
            SELECT DS_TABLE, DS_DIC
            FROM {DB}.CAP_TECH.CAP_TECH_DIM_DICTIONARIES
            WHERE CODE_SET ILIKE '{pattern}' {entity_filter}
            ORDER BY {project_order} {entity_order}
                CASE WHEN ID_ACTIVE = 1 THEN 0 ELSE 1 END
            LIMIT 1
        """
        try:
            res = session.sql(dict_query).collect()
            if res and res[0][0]:
                ods_table = res[0][0]
                ods_column = res[0][1] if len(res[0]) > 1 and res[0][1] else "DS_DIC"
                return ods_table, ods_column
        except Exception as e:
            print(f"Error querying DIM_DICTIONARIES for CODE_SET '{code_set}': {e}")
            break

    return None, None


@lru_cache(maxsize=None)
def _in_xls_dictionary(code_set, entities=None):
    """True si (ENTITY, CODE_SET) esta en el diccionario manual (Excel)."""
    q = f"""
        SELECT 1 FROM {XLS_DICTIONARY_TABLE}
        WHERE CODE_SET ILIKE '{_sql_str(code_set)}' {_entity_filter(entities)}
        LIMIT 1
    """
    try:
        return bool(session.sql(q).collect())
    except Exception as e:
        print(f"Error buscando CODE_SET '{code_set}' en {XLS_DICTIONARY_TABLE}: {e}")
        return False


# ---------------------------------------------------------------------------
# Fallback: CODE_SET que no esta en DIM_DICTIONARIES -> tablas STA de SAP
# ---------------------------------------------------------------------------
@lru_cache(maxsize=None)
def _sta_table_info(table):
    """(esquema, ((columna, tipo), ...)) de una tabla STA, o (None, ())."""
    q = f"""
        SELECT TABLE_SCHEMA, COLUMN_NAME, DATA_TYPE
        FROM {DB}.INFORMATION_SCHEMA.COLUMNS
        WHERE UPPER(TABLE_NAME) = UPPER('{table}')
        ORDER BY ORDINAL_POSITION
    """
    try:
        rows = session.sql(q).collect()
    except Exception as e:
        print(f"Error leyendo columnas de {table}: {e}")
        return None, ()
    if not rows:
        return None, ()
    return rows[0][0], tuple((r[1], str(r[2]).upper()) for r in rows)


@lru_cache(maxsize=None)
def find_code_set_in_sta_tables(code_set):
    """
    Busca el CODE_SET (igualdad, sin mayusculas/espacios) en STA_SELECT_OPTIONS_TABLES,
    por orden. Devuelve (tabla_sta, columna_donde_se_encontro) o (None, None).
    """
    safe = str(code_set).replace("'", "''")

    for tbl in STA_SELECT_OPTIONS_TABLES:
        schema, cols = _sta_table_info(tbl)
        if not cols:
            print(f"[WARN] {tbl} no encontrada en {DB}.INFORMATION_SCHEMA.")
            continue

        text_cols = [c for c, t in cols if t in _TEXT_TYPES]
        hinted = [c for c in text_cols if c.upper() in STA_CODE_SET_COLUMN_HINTS]
        rest = [c for c in text_cols if c not in hinted]
        groups = [g for g in (hinted, rest) if g]

        for group in groups:
            quoted = ['"' + c + '"' for c in group]
            conds = " OR ".join(f"TRIM(UPPER({q})) = UPPER('{safe}')" for q in quoted)
            cases = " ".join(
                f"WHEN TRIM(UPPER({q})) = UPPER('{safe}') THEN '{c}'"
                for q, c in zip(quoted, group)
            )
            query = f"""
                SELECT CASE {cases} END
                FROM {DB}.{schema}.{tbl}
                WHERE {conds}
                LIMIT 1
            """
            try:
                res = session.sql(query).collect()
                if res:
                    return tbl, res[0][0]
            except Exception as e:
                print(f"Error buscando CODE_SET '{code_set}' en {tbl}: {e}")
                break  # esta tabla no es consultable: pasar a la siguiente

    return None, None


def resolve_dict_direct_from_dim_dictionaries(dm_sql_query, alias_prefix):
    """
    Fallback por alias cuando no se puede seguir la columna hasta el diccionario.
    Isola alias_prefix (p. ej. D17) en el AST de la query del DM y obtiene su
    CODE_SET. Soporta:
      a) alias de subquery con CODE_SET dentro        (caso original)
      b) alias de tabla CAP_DM_DICTIONARY[_xxx][_TMP]  con CODE_SET en ON/WHERE

    Devuelve (code_set, dict_table).
      - dict_table es el nombre real de la tabla diccionario del DM si el alias
        apunta a una (aunque no se haya podido resolver el CODE_SET).
    """
    if not dm_sql_query or not alias_prefix:
        return None, None

    code_set = None
    dict_table = None
    clean_alias = alias_prefix.upper().strip()

    try:
        parsed_ast = parse_sql(dm_sql_query)

        # a) Alias de subquery (comportamiento original)
        for subq in parsed_ast.find_all((exp.Subquery, exp.Select, exp.Table)):
            subq_alias = subq.alias or (
                subq.this.alias
                if hasattr(subq, "this") and hasattr(subq.this, "alias")
                else None
            )

            if subq_alias and subq_alias.upper() == clean_alias:
                for eq in subq.find_all(exp.EQ):
                    left_name = (
                        eq.this.name.upper()
                        if isinstance(eq.this, exp.Column)
                        else eq.this.sql().upper()
                    )
                    if "CODE_SET" in left_name:
                        code_set = (
                            eq.expression.this
                            if isinstance(eq.expression, exp.Literal)
                            else eq.expression.sql()
                        )
                        code_set = code_set.strip("'\"")
                        break
                if code_set:
                    break

        # b) Tabla CAP_DM_DICTIONARY_* directa (cualquier variante: BE, ENERGY, AGORA...)
        dict_tbl_node = find_dictionary_table_for_alias(parsed_ast, clean_alias)
        if dict_tbl_node is not None:
            dict_table = dict_tbl_node.name
            if not code_set:
                code_set = extract_code_set_for_table(dict_tbl_node, clean_alias)
    except Exception as e:
        print(f"AST Parsing error on dict lookup for {alias_prefix}: {e}")

    if not code_set and dict_table:
        print(
            f"[WARN] Diccionario {dict_table} (alias {clean_alias}): "
            f"no se pudo extraer el CODE_SET."
        )
    return code_set, dict_table


def resolve_dictionary_origin(code_set, entities, dict_table):
    """
    Origen de un valor de CAP_DM_DICTIONARY_*, en el mismo orden en que lo
    carga LOAD_DICTIONARY_CAP:
      1) CAP_TECH_DIM_DICTIONARIES -> ('DIM', tabla ODS, columna ODS)
      2) diccionario manual (Excel) -> ('XLS', CAP_STA_XLS_DICTIONARY, campo)
      3) SELECT_OPTIONS de SAP     -> ('SELECT_OPTIONS', tabla STA, campo)
    o (None, None, None).
    """
    if not code_set:
        return None, None, None

    ods_table, ods_col = _lookup_dim_dictionaries(code_set, dict_table, entities)
    if ods_table:
        return "DIM", ods_table, ods_col

    if _in_xls_dictionary(code_set, entities):
        field = code_set if STA_FIELD_MODE == "CODE_SET" else "DS_DIC"
        return "XLS", sanitize_table_name(XLS_DICTIONARY_TABLE), field

    sta_tbl, sta_col = find_code_set_in_sta_tables(code_set)
    if sta_tbl:
        return "SELECT_OPTIONS", sta_tbl, (code_set if STA_FIELD_MODE == "CODE_SET" else sta_col)

    return None, None, None


# ---------------------------------------------------------------------------
# Resolución recursiva de columnas a través de CTEs y subqueries
# ---------------------------------------------------------------------------
def collect_ctes(parsed_ast):
    """Mapa NOMBRE_CTE -> SELECT de la CTE (para todo el AST)."""
    ctes = {}
    for cte in parsed_ast.find_all(exp.CTE):
        if cte.alias:
            ctes[cte.alias.upper()] = cte.this
    return ctes


def _sources(select):
    """
    Fuentes del FROM/JOIN de un SELECT: ALIAS -> exp.Table | exp.Select (subquery).
    """
    srcs = {}
    frm = select.args.get("from") or select.args.get("from_")
    if frm is not None:
        _collect_from_node(frm.this, srcs)
    for j in select.args.get("joins") or []:
        _collect_from_node(j.this, srcs)
    return srcs


def _collect_from_node(node, srcs):
    """
    Recorre un nodo del FROM/JOIN y anota ALIAS -> Table | Select.
    Soporta JOINs anidados entre paréntesis: FROM (A JOIN B ON ...) JOIN C ON ...
    """
    if node is None:
        return

    if isinstance(node, exp.Table):
        srcs[(node.alias or node.name).upper()] = node

    elif isinstance(node, exp.Subquery):
        inner = node.this
        if isinstance(inner, (exp.Select, exp.Union)):
            sel = _as_select(inner)
            if sel is not None and node.alias:
                srcs[node.alias.upper()] = sel
        else:
            # (A JOIN B ...) entre paréntesis: lo de dentro son fuentes de primer nivel
            _collect_from_node(inner, srcs)

    elif isinstance(node, exp.Paren):
        _collect_from_node(node.this, srcs)

    # JOINs colgados de este nodo (p. ej. Table A con joins=[B])
    for j in node.args.get("joins") or []:
        _collect_from_node(j.this, srcs)


def _find_projection(select, col_name):
    for e in select.expressions:
        name = e.alias_or_name
        if name and name.upper().strip('"') == col_name.upper():
            return e
    return None


def _is_star(e):
    """True para `*` y para `alias.*`."""
    return isinstance(e, exp.Star) or (
        isinstance(e, exp.Column) and isinstance(e.this, exp.Star)
    )


def _as_select(node):
    """Normaliza Union/Subquery/Paren a su primer SELECT."""
    if node is None or isinstance(node, exp.Select):
        return node
    return node.find(exp.Select)


def _primary_column(expr):
    """
    PARCHE 3: columna "de valor" de una expresión. En CASE / IFF / COALESCE
    se prefiere la columna de las ramas de resultado, no la de la condición.
    """
    node = expr.this if isinstance(expr, exp.Alias) else expr
    candidates = []
    if isinstance(node, exp.Case):
        candidates = [i.args.get("true") for i in node.args.get("ifs") or []]
        candidates.append(node.args.get("default"))
    elif isinstance(node, exp.If):
        candidates = [node.args.get("true"), node.args.get("false")]
    elif isinstance(node, exp.Coalesce):
        candidates = [node.this] + list(node.expressions)
    for c in candidates:
        if c is not None:
            cols = list(c.find_all(exp.Column))
            if cols:
                return cols[0]
    cols = list(expr.find_all(exp.Column))
    return cols[0] if cols else None


def _source_has_column(src, col_name, ctes, depth=0):
    """
    True/False si se puede verificar que la fuente expone la columna;
    None si no se puede saber (tabla física sin metadatos, o SELECT * sin resolver).
    """
    if depth > 25:
        return None
    if isinstance(src, exp.Table):
        name = src.name.upper()
        if not src.args.get("db") and name in ctes:
            return _source_has_column(ctes[name], col_name, ctes, depth + 1)
        # PARCHE 1: tabla/vista física -> consultar INFORMATION_SCHEMA
        cols = get_physical_columns(src.name)
        if cols is None:
            return None
        return col_name.upper() in cols

    sel = _as_select(src)
    if sel is None:
        return None
    if _find_projection(sel, col_name) is not None:
        return True
    if any(_is_star(e) for e in sel.expressions):
        return None
    return False


_warned_ambiguous = set()   # para avisar una sola vez por tabla/fuentes


def resolve_origin(select, col_name, ctes, depth=0, expr=None, want_node=False, info=None):
    """
    Igual que antes, pero rellena info["reason"] cuando no puede resolver:
      "constant"      -> la columna es un literal / función sin columnas
      "no_candidates" -> el calificador no corresponde a ninguna fuente
      "ambiguous"     -> varias fuentes posibles y no se puede decidir
    info["skip_tables"] (opcional): nombres en mayúsculas de tablas que se descartan
    cuando hay varias fuentes (p. ej. la propia tabla y su _LAST en patrones CDC).
    info["trail"]: se va rellenando con (SELECT, alias de la fuente elegida) de
    cada nivel recorrido (lo usa la resolución de diccionarios).
    """
    select = _as_select(select)
    if select is None or depth > 25:
        return None, None
    if info is None:
        info = {}

    if expr is None:
        expr = _find_projection(select, col_name)

    srcs = _sources(select)

    if expr is None:
        src_col = col_name
        stars = [e for e in select.expressions if _is_star(e)]
        qualified = [
            e.table.upper()
            for e in stars
            if isinstance(e, exp.Column) and e.table
        ]
        if qualified:
            candidates = [srcs[q] for q in qualified if q in srcs]
        else:
            candidates = list(srcs.values())
    else:
        c0 = _primary_column(expr)
        if c0 is None:
            info["reason"] = "constant"      # literal / función sin columnas
            return None, None
        src_col = c0.name
        qualifier = (c0.table or "").upper() or None
        if qualifier:
            candidates = [srcs[qualifier]] if qualifier in srcs else []
        else:
            candidates = list(srcs.values())

    if not candidates:
        info["reason"] = "no_candidates"
        return None, None

    # Descarta la propia tabla / su _LAST si hay más de una fuente
    skip = info.get("skip_tables")
    if len(candidates) > 1 and skip:
        kept = [
            c for c in candidates
            if not (isinstance(c, exp.Table) and c.name.upper() in skip)
        ]
        if kept:
            candidates = kept

    if len(candidates) == 1:
        src = candidates[0]
    else:
        verdicts = [(c, _source_has_column(c, src_col, ctes)) for c in candidates]
        confirmed = [c for c, v in verdicts if v is True]
        maybes = [c for c, v in verdicts if v is None]
        if confirmed:
            src = confirmed[0]
        elif len(maybes) == 1:
            src = maybes[0]
        else:
            info["reason"] = "ambiguous"
            return None, None

    src_alias = next((a for a, s in srcs.items() if s is src), None)
    info.setdefault("trail", []).append((select, src_alias))

    if isinstance(src, exp.Table):
        name = src.name.upper()
        if not src.args.get("db") and name in ctes:
            return resolve_origin(
                ctes[name], src_col, ctes, depth + 1, want_node=want_node, info=info
            )
        return (src if want_node else src.name), src_col

    return resolve_origin(src, src_col, ctes, depth + 1, want_node=want_node, info=info)


def resolve_dict_via_lineage(select_ast, col_name, ctes, expr, default_col):
    """
    Se sigue la columna (CTEs/subqueries) hasta la tabla física y, si es un
    CAP_DM_DICTIONARY_*, se sacan CODE_SET y ENTITY de los SELECT recorridos.
    Devuelve (dict_table, code_set, entities, dwh_col); dict_table None si la
    columna no viene de un diccionario.
    """
    info = {}
    node, phys_col = resolve_origin(
        select_ast, col_name, ctes, expr=expr, want_node=True, info=info
    )
    if node is None or not is_dictionary_table(node.name):
        return None, None, None, default_col

    code_set, entities = dict_filters_from_trail(info.get("trail", []))
    if not code_set:
        # CODE_SET fuera del camino de la columna (p. ej. en el ON de otro nivel)
        code_set = extract_code_set_for_table(node, (node.alias or node.name).upper())
    if not code_set:
        print(f"[WARN] Diccionario {node.name}: no se pudo extraer el CODE_SET de {col_name}.")
    return node.name, code_set, entities, phys_col or default_col


# ---------------------------------------------------------------------------
# Mapeo posicional de INSERT INTO T (c1, c2...) SELECT e1, e2...
# ---------------------------------------------------------------------------
def _insert_column_map(parsed_ast):
    """PARCHE 2: {COLUMNA_DESTINO: proyección} por posición."""
    if not isinstance(parsed_ast, exp.Insert):
        return {}
    schema = parsed_ast.this
    if not isinstance(schema, exp.Schema) or not schema.expressions:
        return {}
    sel = _as_select(parsed_ast.expression)
    if sel is None:
        return {}
    names = [c.name.upper() for c in schema.expressions]
    projs = sel.expressions
    if len(names) != len(projs) or any(_is_star(p) for p in projs):
        return {}
    return dict(zip(names, projs))


def build_robust_alias_map(sql_query, clean_current, exclude=None):
    """
    Fallback por regex. Ahora ignora:
      - nombres de CTE (exclude), p. ej. 'ODS' cuando es "WITH ODS AS (...)"
      - la propia tabla y su <tabla>_LAST (patrón CDC)
    """
    exclude = {e.upper() for e in (exclude or set())}
    cur = (clean_current or "").upper()
    self_names = {cur, f"{cur}_LAST"} if cur else set()

    def _skip(clean_tbl):
        u = clean_tbl.upper()
        return u in self_names or u in exclude

    alias_map = {}

    subquery_pattern = re.compile(
        r"\(\s*SELECT\b.*?\bFROM\s+([A-Za-z0-9_.]+).*?\)\s+([A-Za-z0-9_]+)",
        re.IGNORECASE | re.DOTALL,
    )
    for match in subquery_pattern.finditer(sql_query):
        phys_tbl = match.group(1)
        alias = match.group(2).upper()
        clean_tbl = sanitize_table_name(phys_tbl)

        if clean_tbl and not _skip(clean_tbl):
            if "INFORMATION_SCHEMA" not in phys_tbl.upper() and "CAP_TECH" not in phys_tbl.upper():
                alias_map[alias] = phys_tbl

    table_pattern = re.compile(
        r"\b(?:FROM|JOIN)\s+([A-Za-z0-9_.]+)(?:\s+[aA][sS]\s+|\s+)([A-Za-z0-9_]+)\b",
        re.IGNORECASE,
    )
    for match in table_pattern.finditer(sql_query):
        phys_tbl = match.group(1)
        alias = match.group(2).upper()

        if alias in ["ON", "WHERE", "LEFT", "RIGHT", "INNER", "OUTER", "JOIN", "SET", "QUALIFY"]:
            alias = (sanitize_table_name(phys_tbl) or phys_tbl).upper()

        clean_tbl = sanitize_table_name(phys_tbl)
        if (
            clean_tbl
            and not _skip(clean_tbl)
            and alias not in alias_map
            and "INFORMATION_SCHEMA" not in phys_tbl.upper()
            and "CAP_TECH" not in phys_tbl.upper()
            and "LAST_UPDATE" not in phys_tbl.upper()
        ):
            alias_map[alias] = phys_tbl

    return alias_map


def get_field_origin_from_sql(sql_query, target_field_name, current_target_table=None):
    if not sql_query:
        return None, None

    clean_current = (
        sanitize_table_name(current_target_table) if current_target_table else ""
    )

    try:
        parsed_ast = parse_sql(sql_query)
        select_ast = extract_primary_select(parsed_ast)
        if select_ast is None:
            return None, None

        # 1) Camino principal: AST recursivo
        ctes = collect_ctes(parsed_ast)
        imap = _insert_column_map(parsed_ast)
        pos_expr = imap.get(target_field_name.upper().strip('"'))

        info = {
            "skip_tables": (
                {clean_current.upper(), f"{clean_current.upper()}_LAST"}
                if clean_current else set()
            )
        }
        tbl, col = resolve_origin(
            select_ast, target_field_name, ctes, expr=pos_expr, info=info
        )
        if (
            tbl
            and "CAP_TECH" not in tbl.upper()
            and "INFORMATION_SCHEMA" not in tbl.upper()
        ):
            return tbl, col

        # Constante / función sin columnas: no hay origen. NO se adivina por regex.
        if info.get("reason") == "constant":
            return None, None

        # 2) Fallback por regex (sin CTEs, sin la propia tabla, sin duplicados)
        alias_map = build_robust_alias_map(
            sql_query, clean_current, exclude=set(ctes.keys())
        )
        unique_srcs = {}
        for v in alias_map.values():
            n = sanitize_table_name(v)
            if n:
                unique_srcs.setdefault(n.upper(), v)

        fallback_exprs = [pos_expr] if pos_expr is not None else select_ast.expressions
        for expr in fallback_exprs:
            col_alias = expr.alias or (
                expr.name if isinstance(expr, exp.Column) else None
            )
            if pos_expr is not None or (
                col_alias and col_alias.upper().strip('"') == target_field_name.upper()
            ):
                col_ref = _primary_column(expr)
                if col_ref is not None:
                    src_col = col_ref.name
                    prefix_alias = col_ref.table.upper() if col_ref.table else None

                    if prefix_alias and prefix_alias in alias_map:
                        return alias_map[prefix_alias], src_col
                    if len(unique_srcs) == 1:
                        return next(iter(unique_srcs.values())), src_col
                break

        if len(unique_srcs) == 1:
            return next(iter(unique_srcs.values())), target_field_name

        if unique_srcs:
            key = (clean_current, frozenset(unique_srcs))
            if key not in _warned_ambiguous:     # un aviso por tabla, no por columna
                _warned_ambiguous.add(key)
                print(
                    f"[WARN] Origen ambiguo en {clean_current} "
                    f"(primera columna afectada: {target_field_name}; "
                    f"motivo AST: {info.get('reason', 'n/a')}): "
                    f"fuentes {list(unique_srcs.values())}"
                )

        return None, None
    except Exception as e:
        print(f"Error parsing SQL for field {target_field_name}: {e}")
        return None, None


def extract_sta_expression_from_ods(ods_sql_query, target_ods_col):
    """
    Solo se usa ya en la rama de diccionarios (no pasa por trace_upstream_hops).
    Devuelve el campo/expresión de STA que alimenta la columna ODS.
    """
    if not ods_sql_query or not target_ods_col:
        return target_ods_col

    try:
        parsed_ast = parse_sql(ods_sql_query)

        with_node = parsed_ast.find(exp.With)
        if with_node:
            for cte in with_node.expressions:
                cte_ast = cte.this
                for expr in cte_ast.expressions:
                    col_alias = expr.alias or (
                        expr.name if isinstance(expr, exp.Column) else None
                    )
                    if (
                        col_alias
                        and col_alias.upper().strip('"') == target_ods_col.upper()
                    ):
                        raw_expr = (
                            expr.this.sql()
                            if isinstance(expr, exp.Alias)
                            else expr.sql()
                        )
                        return strip_table_alias_prefix(raw_expr)

        select_ast = extract_primary_select(parsed_ast)
        if select_ast:
            for expr in select_ast.expressions:
                col_alias = expr.alias or (
                    expr.name if isinstance(expr, exp.Column) else None
                )
                if (
                    col_alias
                    and col_alias.upper().strip('"') == target_ods_col.upper()
                ):
                    raw_expr = (
                        expr.this.sql()
                        if isinstance(expr, exp.Alias)
                        else expr.sql()
                    )
                    return strip_table_alias_prefix(raw_expr)

        return strip_table_alias_prefix(target_ods_col)
    except Exception:
        return strip_table_alias_prefix(target_ods_col)


# ---------------------------------------------------------------------------
# Trazado capa a capa (tablas por master, vistas por DDLVIEWS)
# ---------------------------------------------------------------------------
def _pick_hop(hops, token):
    for h in hops:
        if h["table"] and token in h["table"].upper():
            return h
    return None


def is_origin_table(table):
    """CAP_STA_* o Excel manual (CAP_TECH_XLS_*): fin del trazado."""
    return bool(table and ORIGIN_TABLE_RE.search(table))


def build_lineage_path(hops):
    """Ruta completa 'TABLA.COL (kind) <- TABLA.COL (kind) <- ...'."""
    return " <- ".join(
        f"{h['table']}.{h['column']}" + (f" ({h['kind']})" if h["kind"] else "")
        for h in hops
    )


def dictionary_label(entities, code_set):
    """'DICT:SITE|COUNTRY/ID_COUNTRY' para el lineage_path."""
    return f"DICT:{'|'.join(entities) + '/' if entities else ''}{code_set}"


def _main_source_table(sql, current_table):
    """
    Tabla del FROM principal de una query (siguiendo CTEs y subqueries), sin la
    propia tabla ni su _LAST. Es "la tabla de la que viene" una tabla cuando una
    columna (p. ej. AUDIT_LOAD_JOB) se rellena con un literal.
    """
    try:
        parsed = parse_sql(sql)
    except Exception:
        return None
    select = extract_primary_select(parsed)
    ctes = collect_ctes(parsed)
    cur = (sanitize_table_name(current_table) or "").upper()
    for _ in range(25):
        if select is None:
            return None
        frm = select.args.get("from") or select.args.get("from_")
        node = frm.this if frm is not None else None
        while isinstance(node, exp.Paren):
            node = node.this
        if isinstance(node, exp.Subquery):
            select = _as_select(node.this)
            continue
        if isinstance(node, exp.Table):
            name = node.name.upper()
            if not node.args.get("db") and name in ctes:
                select = _as_select(ctes[name])
                continue
            return None if name in (cur, f"{cur}_LAST") else node.name
        return None
    return None


def _table_source_fallback(table, column, sql, audit):
    """
    Fuente de una tabla cuando su SQL no resuelve la columna (o no hay SQL):
      1) AUDIT_RECORD_SOURCE de sus filas (sin SQL, o columnas de auditoria)
      2) TABLE_SOURCE_OVERRIDES (excepciones manuales)
      3) columnas de auditoria: la tabla del FROM principal de su SQL
    Devuelve (tabla, kind) o (None, None).
    """
    if not sql or audit:
        src = get_record_source(table, column)
        if src:
            return src, "AUDIT_RECORD_SOURCE"
    src = TABLE_SOURCE_OVERRIDES.get(table.upper())
    if src:
        return src, "SOURCE_OVERRIDE"
    if audit and sql:
        src = sanitize_table_name(_main_source_table(sql, table))
        if src:
            return src, "MAIN_SOURCE"
    return None, None


def _dictionary_in_sql(sql, column):
    """
    Si en la query de una tabla intermedia la columna sale de un
    CAP_DM_DICTIONARY_* (p. ej. CAP_DM_OBJECTS_PER_CHARACTERISTIC_TMP), devuelve
    (dict_table, dict_col, code_set, entities); si no, None.
    """
    try:
        parsed = parse_sql(sql)
        select = extract_primary_select(parsed)
    except Exception:
        return None
    if select is None:
        return None
    pos_expr = _insert_column_map(parsed).get(column.upper().strip('"'))
    dict_table, code_set, entities, dict_col = resolve_dict_via_lineage(
        select, column, collect_ctes(parsed), pos_expr, column
    )
    if not dict_table:
        return None
    return dict_table, dict_col, code_set, entities


def trace_upstream_hops(start_table, start_column, audit=False):
    """
    Traza tabla a tabla hasta la STA. audit=True para AUDIT_LOAD_JOB /
    AUDIT_RECORD_SOURCE: si el SQL las rellena con un literal se salta a la
    tabla de la que viene (AUDIT_RECORD_SOURCE o FROM principal).
    """
    current_table = sanitize_table_name(start_table)
    current_col = start_column

    hops = [{"table": current_table, "column": current_col, "sql": None, "kind": None}]
    visited = {((current_table or "").upper(), (current_col or "").upper())}
    max_hops = MAX_HOPS

    while current_table and max_hops > 0:
        max_hops -= 1

        # Al llegar a la STA (o a un Excel manual) se termina: es el origen
        if is_origin_table(current_table):
            break

        # Tabla -> master ETL ; Vista -> DDLVIEWS
        kind, sql = get_definition(current_table)
        upstream_tbl_raw = upstream_col = None
        if sql:
            hops[-1]["sql"] = sql
            hops[-1]["kind"] = kind
            upstream_tbl_raw, upstream_col = get_field_origin_from_sql(
                sql, current_col, current_target_table=current_table
            )
        upstream_tbl_clean = sanitize_table_name(upstream_tbl_raw)

        if not upstream_tbl_clean or upstream_tbl_clean.upper() == current_table.upper():
            # Sin origen en su SQL (o sin SQL): fuentes alternativas de la tabla
            fallback, fb_kind = _table_source_fallback(current_table, current_col, sql, audit)
            if not fallback:
                reason = "no se pudo resolver el origen en su SQL" if sql else "sin definición en master/DDLVIEWS"
                print(f"[TRACE] {current_table}.{current_col}: {reason}")
                break
            hops[-1]["kind"] = fb_kind
            upstream_tbl_clean, upstream_col = fallback, current_col

        elif sql and is_dictionary_table(upstream_tbl_clean):
            # Diccionario dentro de una tabla intermedia: misma logica que en el DM
            found = _dictionary_in_sql(sql, current_col)
            if found:
                dict_table, dict_col, code_set, entities = found
                d_kind, d_tbl, d_col = resolve_dictionary_origin(code_set, entities, dict_table)
                label = dictionary_label(entities, code_set)
                hops.append({"table": dict_table, "column": dict_col, "sql": None,
                             "kind": label if d_kind else f"{label}:UNRESOLVED"})
                if d_kind != "DIM":
                    if d_kind:
                        hops.append({"table": d_tbl, "column": d_col, "sql": None,
                                     "kind": "XLS_DICTIONARY" if d_kind == "XLS" else "STA_SELECT_OPTIONS"})
                    break
                upstream_tbl_clean, upstream_col = sanitize_table_name(d_tbl), d_col or "DS_DIC"

        next_col = upstream_col if upstream_col else current_col

        key = (upstream_tbl_clean.upper(), next_col.upper())
        if key in visited:  # evita ciclos
            break
        visited.add(key)

        hops.append({"table": upstream_tbl_clean, "column": next_col, "sql": None, "kind": None})
        current_table = upstream_tbl_clean
        current_col = next_col

    # Ruta completa para trazabilidad / depuración
    path = build_lineage_path(hops)

    # 1. DWH layer
    dwh_hop = _pick_hop(hops, "CAP_DWH") or hops[0]
    dwh_tbl, dwh_col = dwh_hop["table"], dwh_hop["column"]

    # 2. ODS layer
    ods_hop = _pick_hop(hops, "CAP_ODS")
    ods_tbl = ods_hop["table"] if ods_hop else "N/A"
    ods_col = ods_hop["column"] if ods_hop else "N/A"

    # 3. STA layer (la real si se ha alcanzado; si no, se deduce del nombre ODS)
    sta_hop = next((h for h in hops if is_origin_table(h["table"])), None)
    if sta_hop:
        sta_tbl = sta_hop["table"]
    elif ods_tbl != "N/A":
        base_entity = ods_tbl.replace("CAP_ODS_", "").replace("CAP_DWH_", "")
        sta_tbl = f"CAP_STA_{base_entity}"
    else:
        sta_tbl = "N/A"

    if sta_tbl and sta_tbl != "N/A":
        sta_tbl = re.sub(r"^[^A-Za-z0-9_]+", "", sta_tbl)

    # 4. Campo en STA: último campo del lineage_path (origen del trazado)
    sta_col = hops[-1]["column"]

    return dwh_tbl, dwh_col, ods_tbl, ods_col, sta_tbl, sta_col, path, sta_hop is not None


# ---------------------------------------------------------------------------
# 2. Pipeline Execution
# ---------------------------------------------------------------------------
print(f"Fetching base DM query for: {target_table_name}...")
dm_matched_tbl, dm_query = get_etl_query_from_master(target_table_name)
if not dm_query:
    raise SystemExit(f"{target_table_name} no tiene DS_INSERT_QUERY en CAP_TECH_ETL_JOB_MASTER.")

df_target_cols = session.sql(f"""
    SELECT COLUMN_NAME, ORDINAL_POSITION
    FROM {DB}.INFORMATION_SCHEMA.COLUMNS 
    WHERE TABLE_NAME ILIKE '{target_table_name}'
    ORDER BY ORDINAL_POSITION
""").to_pandas()

df_target_cols["COLUMN_NAME"] = df_target_cols["COLUMN_NAME"].str.upper()

parsed_dm_ast = parse_sql(dm_query)
select_dm_ast = extract_primary_select(parsed_dm_ast)
dm_ctes = collect_ctes(parsed_dm_ast)

# Fuentes de primer nivel del DM (solo tablas) para el fallback
alias_map_dm = {
    alias: src.sql()
    for alias, src in _sources(select_dm_ast).items()
    if isinstance(src, exp.Table)
}

full_lineage_results = []

for idx, expr in enumerate(select_dm_ast.expressions):
    dm_target_col = (
        expr.alias
        if expr.alias
        else (expr.name if isinstance(expr, exp.Column) else f"UNNAMED_{idx}")
    ).upper().strip('"')

    ref_cols = list(expr.find_all(exp.Column))
    lineage_path = "N/A"

    if len(ref_cols) >= 1:
        expr_type = "DIRECT_MAPPING" if len(ref_cols) == 1 else "DERIVED_CALCULATION"
        col_ref = _primary_column(expr) or ref_cols[0]
        dwh_alias = col_ref.table.upper() if col_ref.table else "UNKNOWN"
        dwh_col = col_ref.name

        # 1. Diccionario: se sigue la columna (CTEs / subqueries) hasta un
        #    CAP_DM_DICTIONARY_[BE|ENERGY|AGORA|...][_TMP] y se sacan CODE_SET y
        #    ENTITY de los SELECT recorridos. Si no se llega, fallback por alias.
        dm_dict_table, dict_code_set, dict_entities, dwh_col = resolve_dict_via_lineage(
            select_dm_ast, dm_target_col, dm_ctes, expr, dwh_col
        )
        if not dm_dict_table:
            dict_code_set, dm_dict_table = resolve_dict_direct_from_dim_dictionaries(
                dm_query, dwh_alias
            )
            dict_entities = None

        dict_kind, dict_src_tbl, dict_src_col = (
            resolve_dictionary_origin(dict_code_set, dict_entities, dm_dict_table)
            if (dm_dict_table or dict_code_set) else (None, None, None)
        )
        dict_label = dictionary_label(dict_entities, dict_code_set)
        origin_reached = bool(dict_kind)

        if dict_kind == "DIM":
            dwh_tbl = dm_dict_table or dwh_alias
            dwh_c = dwh_col

            ods_tbl = sanitize_table_name(dict_src_tbl)
            ods_c = dict_src_col or "DS_DIC"

            # ODS -> STA con el mismo trazado que el resto de campos
            *_, t_sta_tbl, t_sta_c, t_path, t_reached = trace_upstream_hops(ods_tbl, ods_c)
            dict_hop = build_lineage_path(
                [{"table": dwh_tbl, "column": dwh_c, "kind": dict_label}]
            )
            if t_reached:
                sta_tbl, sta_c = t_sta_tbl, t_sta_c
                lineage_path = f"{dict_hop} <- {t_path}"
            else:
                # Sin trazado completo (p. ej. el ODS se carga con un CALL):
                # se deduce la STA por nombre y el campo de la query del ODS.
                sta_tbl = f"CAP_STA_{ods_tbl.replace('CAP_ODS_', '').replace('CAP_DWH_', '')}"
                _, ods_insert_sql = get_etl_query_from_master(ods_tbl, fuzzy=False)
                if ods_insert_sql and re.match(
                    r"(?is)^\s*(insert|with|select|create)\b", ods_insert_sql
                ):
                    sta_c = extract_sta_expression_from_ods(ods_insert_sql, ods_c)
                else:
                    sta_c = ods_c
                lineage_path = build_lineage_path([
                    {"table": dwh_tbl, "column": dwh_c, "kind": dict_label},
                    {"table": ods_tbl, "column": ods_c, "kind": None},
                    {"table": sta_tbl, "column": sta_c, "kind": None},
                ])

        elif dict_kind in ("XLS", "SELECT_OPTIONS"):
            # Valor del diccionario manual (Excel) o de las SELECT_OPTIONS de SAP:
            # la tabla STA es directamente el origen, sin ODS.
            dwh_tbl, dwh_c = dm_dict_table or dwh_alias, dwh_col
            ods_tbl, ods_c = "N/A", "N/A"
            sta_tbl, sta_c = dict_src_tbl, dict_src_col
            lineage_path = build_lineage_path([
                {"table": dwh_tbl, "column": dwh_c, "kind": dict_label},
                {"table": sta_tbl, "column": sta_c,
                 "kind": "XLS_DICTIONARY" if dict_kind == "XLS" else "STA_SELECT_OPTIONS"},
            ])

        elif dm_dict_table:
            dwh_tbl, dwh_c = dm_dict_table, dwh_col
            ods_tbl, ods_c, sta_tbl, sta_c = "N/A", "N/A", "N/A", "N/A"
            if dict_code_set:
                print(
                    f"[WARN] {dict_label} no esta en DIM_DICTIONARIES, en "
                    f"{XLS_DICTIONARY_TABLE} ni en las tablas STA SELECT_OPTIONS."
                )
            lineage_path = (
                f"{dm_dict_table}.{dwh_col} (DICT:UNRESOLVED"
                + (f":{dict_code_set}" if dict_code_set else ":NO_CODE_SET")
                + ")"
            )

        else:
            # 2. Resolución genérica: CTE -> CTE -> tabla/vista (recursivo)
            phys_tbl, phys_col = resolve_origin(select_dm_ast, dm_target_col, dm_ctes, expr=expr)

            if phys_tbl:
                start_table, start_col = phys_tbl, phys_col
            else:
                start_table, start_col = alias_map_dm.get(dwh_alias, dwh_alias), dwh_col

            start_table_clean = sanitize_table_name(start_table) or start_table

            # 3. Trazado capa a capa: tabla -> master ; vista -> DDLVIEWS
            (
                dwh_tbl, dwh_c, ods_tbl, ods_c, sta_tbl, sta_c, lineage_path, origin_reached
            ) = trace_upstream_hops(
                start_table_clean, start_col, audit=dm_target_col in AUDIT_TRACED_COLUMNS
            )

            if sta_tbl and sta_tbl != "N/A":
                sta_tbl = re.sub(r"^[^A-Za-z0-9_]+", "", sta_tbl)

    else:
        expr_type = "LITERAL_OR_FUNCTION"
        dwh_tbl, dwh_c = "N/A", "N/A"
        ods_tbl, ods_c, sta_tbl, sta_c = "N/A", "N/A", "N/A", "N/A"
        origin_reached = False

    full_lineage_results.append({
        "idx": idx,
        "target_column": dm_target_col,
        "expression_type": expr_type,
        "dwh_table": dwh_tbl,
        "dwh_column": dwh_c,
        "ods_table": ods_tbl,
        "ods_column": ods_c,
        "sta_table": sta_tbl,
        "sta_column": sta_c,
        "origin_reached": origin_reached,
        "lineage_path": lineage_path,
        "raw_expression": expr.sql(),
    })

df_parsed = pd.DataFrame(full_lineage_results)

df_final = pd.merge(
    df_target_cols,
    df_parsed,
    left_on="COLUMN_NAME",
    right_on="target_column",
    how="left",
)

# Print Diagnostic Check
print("\n--- Diagnostic Check for All Lineage Origins ---")
for col_check in [
    "ID_SITE_CAP",
    "DS_SITE_DENSITY",
    "DS_ORIGIN",
    "DS_STREET",
    "DS_CITY",
    "DS_STRONG_ON",
]:
    matched_row = df_final[df_final["COLUMN_NAME"] == col_check]
    if not matched_row.empty:
        row = matched_row.iloc[0]
        print(f"\nTarget Column: {row['COLUMN_NAME']}")
        print(f"  DWH: {row['dwh_table']} -> Field: {row['dwh_column']}")
        print(f"  ODS: {row['ods_table']} -> Field: {row['ods_column']}")
        print(f"  STA: {row['sta_table']} -> Field: {row['sta_column']}")
        print(f"  PATH: {row['lineage_path']}")

# Trazado completo (para revisar las columnas sin origen): fichero temporal, fuera del proyecto
csv_dir = os.path.join(tempfile.gettempdir(), "cap-dm-lineage-excel")
os.makedirs(csv_dir, exist_ok=True)
csv_path = os.path.join(csv_dir, f"{table_name}_lineage.csv")
df_final.to_csv(csv_path, index=False)


# Key Type por convención de nombres CAP (en Snowflake no hay constraints declaradas):
#   ID_<ENTIDAD>_CAP -> PK CAP (clave primaria cifrada)   ID_<ENTIDAD> -> PK Source (clave de negocio)
#   ID_<X>_CAP       -> FK CAP                            ID_<X>       -> FK Source, si existe ID_<X>_CAP
#                                                         en la tabla o X es otra entidad de CAP_DM
def get_dm_entities():
    try:
        rows = session.sql(f"""
            SELECT TABLE_NAME FROM {DB}.INFORMATION_SCHEMA.TABLES
            WHERE TABLE_SCHEMA = 'CAP_DM' AND TABLE_NAME LIKE 'CAP_DM_%_TMP'
        """).collect()
        return {str(r[0]).upper()[len('CAP_DM_'):-len('_TMP')] for r in rows}
    except Exception as e:
        print(f"[WARN] No se pudo leer la lista de entidades de CAP_DM: {e}")
        return set()


def key_type_of(col, entity, cols, dm_entities):
    if not col.startswith('ID_'):
        return ''
    if col == f'ID_{entity}_CAP':
        return 'PK CAP'
    if col == f'ID_{entity}':
        return 'PK Source'
    if col.endswith('_CAP'):
        return 'FK CAP'
    if f'{col}_CAP' in cols or col[3:] in dm_entities:
        return 'FK Source'
    return ''


dm_entities = get_dm_entities() - {table_name}
dm_cols = {str(c).upper() for c in df_final['COLUMN_NAME']}
df_final['key_type'] = [key_type_of(str(c).upper(), table_name, dm_cols, dm_entities) for c in df_final['COLUMN_NAME']]
print("Key Type:", {k: v for k, v in zip(df_final['COLUMN_NAME'], df_final['key_type']) if v})


# Format output excel
excel_data = {
    "Created by": args.created_by,
    "Created at": date.today().strftime("%d/%m/%Y"),
    "Data Domain": args.domain,
    "Data Entity": table_name,
}

df_excel = pd.DataFrame(columns=['CAP Full Name', 'Order', 'Reps View', 'CAP Schema', 'Entity View', 'Entity View Field',
                                 'Comments', 'Key Type', 'CAP Full Name Key', 'S1 Full Name', 'S1 System', 'S1 Table', 'S1 Field', 'S1 Field Details',
                                 'S2 Full Name', 'S2 System', 'S2 Table', 'S2 Field', 'S2 Field Details', 'S3 Full Name', 'S3 System', 'S3 Table', 'S3 Field'])

# Extract system and table using str vectorization
sta_table_clean = df_final['sta_table'].str.replace('CAP_STA_', '')

# S1 System: ID_PROJECT de target_table_name en el master (+ excepciones por tabla STA)
@lru_cache(maxsize=None)
def get_id_project_from_master(target_table):
    """ID_PROJECT de la fila del master cuyo DS_TARGET_TABLE es target_table (o None)."""
    safe = str(target_table).strip().replace("'", "''")
    q = f"""
        SELECT ID_PROJECT
        FROM {DB}.CAP_TECH.CAP_TECH_ETL_JOB_MASTER
        WHERE (UPPER(DS_TARGET_TABLE) = UPPER('{safe}')
               OR ENDSWITH(UPPER(DS_TARGET_TABLE), UPPER('.{safe}')))
          AND ID_PROJECT IS NOT NULL
        ORDER BY CASE WHEN UPPER(DS_TARGET_TABLE) = UPPER('{safe}') THEN 1 ELSE 2 END
        LIMIT 1
    """
    try:
        res = session.sql(q).collect()
        if res and res[0][0] is not None and str(res[0][0]).strip():
            return str(res[0][0]).strip()
    except Exception as e:
        print(f"Error leyendo ID_PROJECT de {safe} en el master: {e}")
    return None


def map_id_project_to_s1_system(id_project):
    if not id_project:
        return ""
    key = str(id_project).strip().upper()
    if key in S1_SYSTEM_HANA_PROJECTS:
        return "HANA Pro"
    if key in S1_SYSTEM_C3P_PROJECTS:
        return "C3P"
    return str(id_project).strip()


def resolve_s1_system(sta_table, default_system):
    """Excepciones por nombre de tabla STA; si no hay, el valor por defecto."""
    name = sta_table.upper() if isinstance(sta_table, str) else ""
    for pattern, system in S1_SYSTEM_EXCEPTIONS.items():
        if pattern.upper() in name:
            return system
    return default_system


dm_id_project = get_id_project_from_master(target_table_name)
dm_s1_system = map_id_project_to_s1_system(dm_id_project)
if not dm_id_project:
    print(
        f"[WARN] {target_table_name} no tiene ID_PROJECT en CAP_TECH_ETL_JOB_MASTER: "
        f"S1 System queda vacio salvo excepciones (S1_SYSTEM_EXCEPTIONS)."
    )
else:
    print(f"ID_PROJECT de {target_table_name}: {dm_id_project} -> S1 System: {dm_s1_system}")

s1_system = df_final['sta_table'].apply(lambda t: resolve_s1_system(t, dm_s1_system))
n_exceptions = int((s1_system != dm_s1_system).sum())
if n_exceptions:
    print(f"S1 System: {n_exceptions} fila(s) con excepcion aplicada.")

# s1_table = sta_table_clean.str.split('_').str[1:].str.join('_')
s1_table = (sta_table_clean.str.upper().str.replace("CAP_STA_", "", regex=False).str.replace("CAP_TECH_", "", regex=False).str.replace("SAP_", "", regex=False))

df_excel = pd.DataFrame({
    'Order': range(1, len(df_final) + 1),
    'CAP Schema': 'CAP_DM',
    'Entity View': table_name,
    'Entity View Field': df_final['COLUMN_NAME'],
    'Reps View': 1,
    'S1 System': s1_system,
    'S1 Table': s1_table,
    'S1 Field': df_final['sta_column'].str.upper(),
    'S1 Field Details': '',
    'Comments': '',
    'Key Type': df_final['key_type'],
    'CAP Full Name Key': '',
    'S2 Full Name': '',
    'S2 System': '',
    'S2 Table': '',
    'S2 Field': '',
    'S2 Field Details': '',
    'S3 Full Name': '',
    'S3 System': '',
    'S3 Table': '',
    'S3 Field': '',
})

condition = (
    (df_excel['CAP Schema'] != '') & 
    (df_excel['Entity View'] != '') & 
    (df_excel['Entity View Field'] != '')
)

df_excel['CAP Full Name'] = np.where(
    condition,
    df_excel['CAP Schema'] + ' > ' + df_excel['Entity View'] + ' > ' + df_excel['Entity View Field'],
    ''
)

condition = (
    (df_excel['S1 System'] != '') & 
    (df_excel['S1 Table'] != '') & 
    (df_excel['S1 Field'] != '')
)

df_excel['S1 Full Name'] = np.where(
    condition,
    df_excel['S1 System'] + ' > ' + df_excel['S1 Table'] + ' > ' + df_excel['S1 Field'],
    ''
)

# Campos cuyo origen es la propia ETL: el origen es solo "ETL" y el resto no aplica.
#   - literales / funciones (DT_EXECUTION_DATE...) y AUDIT_LAST_SEEN_DATE
#   - sin origen claro: AUDIT_LOAD_JOB / AUDIT_RECORD_SOURCE sin STA, flags
#     calculados CF_* y columnas cuya tabla fuente no se identifica (UNKNOWN)
no_origin = ~df_final['origin_reached'].fillna(False).astype(bool)
etl_generated = (
    (df_final['expression_type'] == 'LITERAL_OR_FUNCTION')
    | df_final['COLUMN_NAME'].isin(AUDIT_ETL_COLUMNS)
    | (no_origin & (
        df_final['COLUMN_NAME'].isin(AUDIT_TRACED_COLUMNS)
        | df_final['COLUMN_NAME'].str.startswith('CF_')
        | df_final['lineage_path'].fillna('').str.startswith('UNKNOWN.')
    ))
).to_numpy()
df_excel.loc[etl_generated, ['S1 Full Name', 'S1 System']] = 'ETL'
df_excel.loc[etl_generated, ['S1 Table', 'S1 Field']] = ''

# 1. Define the desired order
column_order = [
    'CAP Full Name',
    'Order',
    'Reps View',
    'CAP Schema',
    'Entity View',
    'Entity View Field',
    'Comments',
    'Key Type',
    'CAP Full Name Key',
    'S1 Full Name',
    'S1 System',
    'S1 Table',
    'S1 Field',
    'S1 Field Details',
    'S2 Full Name',
    'S2 System',
    'S2 Table',
    'S2 Field',
    'S2 Field Details',
    'S3 Full Name',
    'S3 System',
    'S3 Table',
    'S3 Field'
]

# 2. Reorder the DataFrame columns before export
df_excel = df_excel[column_order]

# Mismo nombre que cita el documento de entidad: <vista en minusculas> <YYYYMMDD>.xlsx
file_path = os.path.join(args.output_dir, f'{view_name.lower()} {date.today():%Y%m%d}.xlsx')

# --------------------------------------------------
# COLORS
# --------------------------------------------------
dark_gray = "404040"
medium_gray = "808080"
light_gray = "D9D9D9"
green = "92D050"
white = "FFFFFF"
black = "000000"

thin_gray = Side(style="thin", color="A6A6A6")

with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
    df_excel.to_excel(writer, index=False, sheet_name="Sheet1")
    worksheet = writer.sheets["Sheet1"]

    # --------------------------------------------------
    # 1. INSERT SPACE ABOVE THE DATA TABLE
    # --------------------------------------------------
    # to_excel writes headers in row 1 and data from row 2.
    # Inserting 6 rows moves headers to row 7 and data to row 8.
    worksheet.insert_rows(1, amount=6)

    title_row = 5
    group_row = 6
    header_row = 7
    data_start_row = 8

    last_col = worksheet.max_column
    last_letter = get_column_letter(last_col)

    # --------------------------------------------------
    # 2. METADATA SECTION ABOVE THE TABLE
    # --------------------------------------------------
    metadata = [
        ("B1", "Formula", "B2", "To Cellnex DGC"),
        ("D1", "Created by", "E1", f"{excel_data['Created by']}"),
        ("D2", "Created at", "E2", f"{excel_data['Created at']}"),
        ("G1", "Data Domain", "H1", f"{excel_data['Data Domain']}"),
        ("G2", "Data Entity", "H2", f"{excel_data['Data Entity']}")
    ]

    for label_cell, label, value_cell, value in metadata:
        worksheet[label_cell] = label
        worksheet[label_cell].font = Font(bold=True, color=black, size=9)
        worksheet[label_cell].fill = PatternFill("solid", fgColor=light_gray)
        worksheet[label_cell].alignment = Alignment(
            horizontal="center", vertical="center"
        )

        worksheet[value_cell] = value
        worksheet[value_cell].font = Font(color=black, size=9)
        worksheet[value_cell].alignment = Alignment(
            horizontal="center", vertical="center"
        )

    worksheet.row_dimensions[1].height = 18
    worksheet.row_dimensions[2].height = 18

    # --------------------------------------------------
    # 3. MAIN TABLE TITLE (no borders)
    # --------------------------------------------------
    title_groups = [
        (1, 7, "CAP", "00B0F0"),
        (8, 9, "", "92D050"),
        (10, 14, "SOURCE 1", "ED7D31"),
        (15, 19, "SOURCE 2", "4472C4"),
        (20, last_col, "SOURCE 3", "7030A0"),
    ]

    for start_col, end_col, title, color in title_groups:
        if start_col > last_col:
            continue

        end_col = min(end_col, last_col)

        if start_col < end_col:
            worksheet.merge_cells(
                start_row=title_row,
                start_column=start_col,
                end_row=title_row,
                end_column=end_col
            )

        cell = worksheet.cell(title_row, start_col)
        cell.value = title
        cell.fill = PatternFill("solid", fgColor=color)
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border()  # no border

    worksheet.row_dimensions[title_row].height = 20

    # --------------------------------------------------
    # 4. GROUP HEADERS (no borders)
    # --------------------------------------------------
    groups = [
        (1, 1, "ID_COLUMN"),
        (2, 6, ""),
        (7, 7, "COMMENTS"),
        (8, 8, "KEY_TYPE"),
        (9, 9, "ID_COLUMN_KEY"),
        (10, 10, "ID_SYSTEM_FIELD"),
        (11, 11, "SYSTEM"),
        (12, 12, "TABLE"),
        (13, 13, "FIELD"),
        (14, 14, ""),
        (15, 15, "ID_SYSTEM_FIELD"),
        (16, 16, "SYSTEM"),
        (17, 17, "TABLE"),
        (18, 18, "FIELD"),
        (19, 19, ""),
        (20, 20, "ID_SYSTEM_FIELD"),
        (21, 21, "SYSTEM"),
        (22, 22, "TABLE"),
        (23, 23, "FIELD"),
        (24, 24, "")
    ]

    for start_col, end_col, label in groups:
        if start_col > last_col:
            continue

        end_col = min(end_col, last_col)

        if start_col != end_col:
            worksheet.merge_cells(
                start_row=group_row,
                start_column=start_col,
                end_row=group_row,
                end_column=end_col
            )

        cell = worksheet.cell(group_row, start_col)
        cell.value = label
        cell.fill = PatternFill("solid", fgColor=dark_gray)
        cell.font = Font(bold=True, color=white, size=9)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = Border()  # no border

    worksheet.row_dimensions[group_row].height = 17

    # --------------------------------------------------
    # 5. COLUMN HEADERS (row 7 = dataframe column names)
    # --------------------------------------------------
    for cell in worksheet[header_row]:
        cell.fill = PatternFill("solid", fgColor=dark_gray)
        cell.font = Font(bold=True, color=white, size=9)
        cell.alignment = Alignment(
            horizontal="left",
            vertical="center",
            wrap_text=True
        )
        cell.border = Border()  # no border

    worksheet.row_dimensions[header_row].height = 22

    # --------------------------------------------------
    # 6. DATA ROWS AND BORDERS (from row 8)
    # --------------------------------------------------
    for row_idx in range(data_start_row, worksheet.max_row + 1):
        for col_idx in range(1, last_col + 1):
            cell = worksheet.cell(row_idx, col_idx)

            cell.font = Font(size=9, color=black)
            cell.border = Border(bottom=thin_gray)
            cell.alignment = Alignment(vertical="center")

            if (row_idx - data_start_row) % 2 == 1:
                cell.fill = PatternFill("solid", fgColor="F2F2F2")

        worksheet.row_dimensions[row_idx].height = 16

    # --------------------------------------------------
    # 7. CENTER ORDER AND REPS VIEW
    # --------------------------------------------------
    for col_name in ["order", "reps view"]:
        matching_cols = [
            idx + 1
            for idx, name in enumerate(df_excel.columns)
            if str(name).strip().lower() == col_name
        ]

        for col_idx in matching_cols:
            for row_idx in range(header_row, worksheet.max_row + 1):
                worksheet.cell(
                    row=row_idx, column=col_idx
                ).alignment = Alignment(
                    horizontal="center",
                    vertical="center"
                )

    # --------------------------------------------------
    # 8. AUTO-ADJUST COLUMN WIDTHS
    # --------------------------------------------------
    for col_idx, col_name in enumerate(df_excel.columns, start=1):
        col_letter = get_column_letter(col_idx)

        header_len = len(str(col_name))
        data_max = max(
            (len(str(value)) for value in df_excel[col_name].dropna()),
            default=0
        )

        worksheet.column_dimensions[col_letter].width = max(
            min(int(max(header_len, data_max) * 1.1) + 3, 45),
            12
        )

    worksheet.column_dimensions["B"].width = max(
        worksheet.column_dimensions["B"].width, 25
    )
    worksheet.column_dimensions["D"].width = max(
        worksheet.column_dimensions["D"].width, 20
    )

    # Freeze the headers when scrolling
    worksheet.freeze_panes = f"A{data_start_row}"

    # Remove gridlines for a cleaner report
    worksheet.sheet_view.showGridLines = False

time_final = datetime.now()

session.close()

print(f"Lineage CSV: {os.path.abspath(csv_path)}")
print(f"Excel file created: {os.path.abspath(file_path)}")
print(f"Total time elapsed: {(time_final - time_initial).total_seconds():.3f}s")