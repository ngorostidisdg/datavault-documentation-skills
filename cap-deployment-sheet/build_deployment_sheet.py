"""Fill the CAP deployment sheet (Word template) from a release tag and its Jira issue. Snowflake access is read-only."""
import os
import re
import sys
import json
import shutil
import zipfile
import argparse
import subprocess
import datetime
from xml.sax.saxutils import escape
from snowflake.snowpark import Session

SKILL_DIR = os.path.dirname(os.path.abspath(__file__))

def snowflake_session(database='CAP_DEV'):
    """Session with your own Snowflake user from config/snw_user.json (SSO, externalbrowser) and its secondary roles."""
    with open('config/snw_user.json') as f:
        c = json.load(f)
    c['database'] = database
    session = Session.builder.configs(c).create()
    # Some schemas (CAP_STA, Jira) may only be readable through secondary roles
    session.sql("USE SECONDARY ROLES ALL").collect()
    session.sql(f"USE WAREHOUSE {c['warehouse']}").collect()
    return session

parser = argparse.ArgumentParser(description="Fill the CAP deployment sheet from a release tag and its Jira issue.")
parser.add_argument('--tag-file', required=True,
                    help='Deployment script (.sql). A release tag worksheet with ALTER SESSION SET/UNSET QUERY_TAG also works')
parser.add_argument('--tag', help='Tag CICD name with its version (cdm-9179_v8); default: the QUERY_TAG of the script')
parser.add_argument('--jira-key', help='CDM-XXXXX; derived from the tag name when omitted')
parser.add_argument('--author', default='Nicolas Gorostidi')
parser.add_argument('--database', default='CAP_QUA', help='Target database of the tag')
parser.add_argument('--template', default=os.path.join(SKILL_DIR, 'assets', 'WORD-SUBIDA.docx'))
parser.add_argument('--output', help='Word file (default: DEPLOYMENT_SHEET_<KEY>.docx next to the tag)')
args = parser.parse_args()

tag_sql = open(args.tag_file, encoding='utf-8').read()
# The QUERY_TAG is optional: a plain deployment script has none, and then the Jira key names the release
tag_match = re.search(r"QUERY_TAG\s*=\s*'([^']+)'", tag_sql)
query_tag = tag_match.group(1) if tag_match else None
# The Jira key is the number right after 'cdm' in the tag name, without version suffixes: cdm-9179_v8 -> CDM-9179.
# --tag (the name given in the UI) wins over the QUERY_TAG; --jira-key wins over both (the tag may not be the ticket)
jira_source = args.jira_key or args.tag or query_tag or os.path.basename(args.tag_file)
m = re.search(r'CDM[-_ ]?(\d+)', jira_source.upper())
if not m:
    sys.exit(f"No CDM-XXXXX key in '{jira_source}': pass --jira-key")
jira_key = f'CDM-{m.group(1)}'
tag_name = (args.tag or '').strip() or query_tag or jira_key
if query_tag and tag_name != query_tag:
    print(f"[INFO] Tag CICD '{tag_name}' (the script's QUERY_TAG is '{query_tag}')")
out_dir = os.path.dirname(os.path.abspath(args.tag_file))
args.output = os.path.abspath(args.output or os.path.join(out_dir, f'DEPLOYMENT_SHEET_{jira_key}.docx'))

# Statements are parsed on a copy with string literals and comments blanked out (same length, so positions match
# tag_sql): the SQL stored in DS_INSERT_QUERY of a master job ('CREATE OR REPLACE TABLE ...') is not an object of the tag.
code = re.sub(r"'(?:[^']|'')*'|--[^\n]*",
              lambda m: "'" + ' ' * (len(m.group(0)) - 2) + "'" if m.group(0)[0] == "'" else ' ' * len(m.group(0)), tag_sql)

# With a release tag worksheet, the deployment is only what runs under the query tag: the statements between
# ALTER SESSION SET QUERY_TAG and ALTER SESSION UNSET QUERY_TAG, without those two lines.
# A plain deployment script (no such block) is the deployment as it is, up to its '-- Validacion' section.
blocks = list(re.finditer(r"(?is)ALTER\s+SESSION\s+SET\s+QUERY_TAG\s*=\s*'[^']*'\s*;(.*?)ALTER\s+SESSION\s+UNSET\s+QUERY_TAG\s*;", code))
# Validation section: a comment line that starts with '-- Validacion' (any case, with or without accent, or
# '-- Validation'), after the query-tag block when there is one. Anchored to the start of the line so that comments
# such as '-- After validating row counts' inside the deployment do not cut it.
VALIDATION_RE = re.compile(r'(?im)^[ \t]*--[ \t]*(?:valida(?:c|ç)i[oó]n|validation)\b')
validation_match = VALIDATION_RE.search(tag_sql, blocks[-1].end() if blocks else 0)
if blocks:
    tag_body = '\n\n'.join(tag_sql[b.start(1):b.end(1)].strip() for b in blocks)
else:
    tag_body = tag_sql[:validation_match.start()] if validation_match else tag_sql
    # without the '-- =====' rule that headed the validation section
    tag_body = re.sub(r'(?:\n[ \t]*--[ \t]*[=\-]{10,}[ \t]*)+\s*$', '', '\n' + tag_body.strip()).strip()
    if not tag_body:
        sys.exit(f"{args.tag_file} has no SQL to deploy")

# ---------------------------------------------------------------- Snowflake (read-only)
session = snowflake_session()
fields = {r['DS_FIELDNAME']: r['DS_FIELDVALUE'] for r in session.sql(
    f"SELECT DS_FIELDNAME, DS_FIELDVALUE FROM EXTERNAL_SOURCES.JIRA_PRO.ODS_ISSUES "
    f"WHERE ID_KEY = '{jira_key}' AND FT_DEPTH = 1 AND DS_LASTFIELDNAME IN ('summary', 'description')").collect()}
summary = (fields.get('ISSUES.FIELDS.summary') or '').strip()
description = (fields.get('ISSUES.FIELDS.description') or '').strip()
if not summary:
    sys.exit(f"{jira_key} not found in EXTERNAL_SOURCES.JIRA_PRO.ODS_ISSUES")

objects = re.findall(r'CREATE OR REPLACE (TABLE|SECURE VIEW) (\w+)\.(\w+)', code)
names = ", ".join(f"'{n}'" for _, _, n in objects) or "''"
existing = {(r['TABLE_SCHEMA'], r['TABLE_NAME']) for r in session.sql(
    f"SELECT TABLE_SCHEMA, TABLE_NAME FROM {args.database}.INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME IN ({names})").collect()}

# Existing master jobs changed by the tag (UPDATE CAP_TECH_ETL_JOB_MASTER SET ... WHERE ...): their current values in
# the target database are read (read-only) so the rollback can restore them.
updates = []
for m in re.finditer(r'(?is)\bUPDATE\s+(?:\w+\.)?CAP_TECH\.CAP_TECH_ETL_JOB_MASTER\s+SET\s+(.*?)\s+WHERE\s+(.*?);', code):
    columns = [c.upper() for c in re.findall(r'(?:^|,)\s*(\w+)\s*=', m.group(1))]
    where = tag_sql[m.start(2):m.end(2)].strip()
    new_values = {c.upper(): v.replace("''", "'") for c, v in
                  re.findall(r"(?:^|,)\s*(\w+)\s*=\s*'((?:[^']|'')*)'", tag_sql[m.start(1):m.end(1)])}
    restore = [c for c in columns if not c.startswith('DT_')]   # audit dates are set again to the current time
    rows = session.sql(f"SELECT DS_TARGET_TABLE, DS_JOB_NAME{''.join(', ' + c for c in restore)} "
                       f"FROM {args.database}.CAP_TECH.CAP_TECH_ETL_JOB_MASTER WHERE {where}").collect()
    updates.append({'where': where, 'columns': columns, 'restore': restore, 'new': new_values, 'rows': rows})

# ---------------------------------------------------------------- Field contents
validation = tag_sql[validation_match.start():].strip() if validation_match else ''
# Only comments, no query: as good as empty
if not re.sub(r'(?m)^\s*--.*$', '', validation).strip():
    validation = ''

dm_tables = [n for k, s, n in objects if k == 'TABLE' and s == 'CAP_DM']
# DM tables whose load changes (updated master job) are affected too
dm_tables += sorted({r['DS_TARGET_TABLE'].split('.')[-1].upper() for u in updates for r in u['rows']
                     if r['DS_TARGET_TABLE'] and r['DS_TARGET_TABLE'].split('.')[-1].upper().startswith('CAP_DM_')} - set(dm_tables))
affected = [f"CAP_DM.{t}" for t in dm_tables]
# DD03L only applies when a DM table reads an SAP dictionary
dictionaries = sorted(set(re.findall(r'\b(DD03L|CAP_\w*DICTIONARY\w*)\b', tag_sql, re.I)))

# ETL_JOB_MASTER rows: ID_JOB, ID_PROJECT, DS_SOURCE, DS_ENTITY, DS_PHASE, DS_TARGET_TABLE, DS_JOB_NAME, ...
# Both the snowflake-release-tag form (INSERT ... SELECT <id>, 'P', 'S', ...) and hand-written tags
# (INSERT ... VALUES((select max(id_job)+1 from ...), 'P', 'S', ...)), with or without a column list.
JOB_RE = re.compile(
    r"INSERT\s+INTO\s+(?:\w+\.)?CAP_TECH\.CAP_TECH_ETL_JOB_MASTER\s*(?:\([^)']*\)\s*)?(?:SELECT|VALUES\s*\()"
    r"[^']*?,\s*'([^']*)'\s*,\s*'([^']*)'\s*,\s*'[^']*'\s*,\s*'[^']*'\s*,\s*'[^']*'\s*,\s*'([^']*)'", re.I)
jobs = JOB_RE.findall(tag_sql)
job_names = [j[2] for j in jobs]
jobs_by_source = {}
for project, source, job in jobs:
    jobs_by_source.setdefault((project, source), []).append(job)
if not jobs and re.search(r'(?i)INSERT\s+INTO\s+(?:\w+\.)?CAP_TECH\.CAP_TECH_ETL_JOB_MASTER', code):
    print("[WARN] The tag inserts into CAP_TECH_ETL_JOB_MASTER but none could be parsed: review the rollback by hand.")

# ---------------------------------------------------------------- Validation recovered from the deployment
# Hand-written tags and plain deployment scripts usually have no validation section, and the VALIDATION script came
# out empty. Then it is built from what the deployment does (read-only queries on the target database).
DM_VIEW_RE = re.compile(r'(?is)^CREATE\s+OR\s+REPLACE\s+SECURE\s+VIEW\s+(\w+)\.(\w+)\b.*?\bAS\s+SELECT\s+(.*?)\s+FROM\s+(\w+)\.(\w+)'
                        r'(?:\s+WHERE\s+(.*?))?\s*;$')

def statement_at(pos):
    """Tag statement starting at pos, up to its ';' (found on the copy without literals/comments)."""
    end = code.find(';', pos)
    return tag_sql[pos:end + 1 if end >= 0 else len(tag_sql)]

def view_check(db, schema, view, stmt):
    """Same checks as the snowflake-release-tag validation: rows, PK and business key duplicates / nulls, and
    AUDIT_LOAD_DATE nulls on the _TMP rows the view shows. None when the view is not a plain SELECT of one table."""
    m = DM_VIEW_RE.match(stmt.strip())
    if not m:
        return None
    cols = [c.strip() for c in m.group(3).split(',')]
    bk = [c for c in cols[1:] if c.upper().endswith('_CAP')][:2] if '_LINK_' in view.upper() else cols[1:2]
    if not bk or not all(re.fullmatch(r'\w+', c) for c in [cols[0], *bk]):
        return None
    pk, v, t = cols[0], f"{db}.{schema}.{view}", f"{db}.{m.group(4)}.{m.group(5)}"
    w = f" WHERE {m.group(6).strip()}" if m.group(6) else ""
    return (f"SELECT '{view}' AS VISTA,\n"
            f"  (SELECT COUNT(*) FROM {v}) AS N_FILAS,\n"
            f"  (SELECT COUNT(*) FROM (SELECT {pk} FROM {v} GROUP BY {pk} HAVING COUNT(*) > 1)) AS PK_DUPLICADAS,\n"
            f"  (SELECT COUNT(*) FROM (SELECT {', '.join(bk)} FROM {v} GROUP BY {', '.join(bk)} HAVING COUNT(*) > 1)) AS CLAVE_NEGOCIO_DUPLICADA,\n"
            f"  (SELECT COUNT_IF({pk} IS NULL) FROM {v}) AS PK_NULAS,\n"
            f"  (SELECT COUNT_IF({' OR '.join(f'{c} IS NULL' for c in bk)}) FROM {v}) AS CLAVE_NEGOCIO_NULA,\n"
            f"  (SELECT COUNT(*) FROM {t}{w}) AS N_FILAS_TMP,\n"
            f"  (SELECT COUNT_IF(AUDIT_LOAD_DATE IS NULL) FROM {t}{w}) AS AUDIT_LOAD_DATE_NULOS")

def build_validation(db):
    out = [f"-- Validacion del tag {tag_name} en {db}",
           "-- Generada a partir del deployment (el script no traia seccion de validacion). Solo lectura: ejecutar despues del deployment.",
           "", "-- 1. Sentencias del tag registradas en el historial de CICD (revisar que ninguna haya fallado)",
           # the session runs under the script's QUERY_TAG, which may differ from the tag name given for the documents
           f"SELECT * FROM {db}.CAP_TECH.CAP_TECH_QUERY_HISTORY WHERE "
           + " OR ".join(f"QUERY_TAG ILIKE '{t}'" for t in dict.fromkeys(filter(None, [tag_name, query_tag])))
           + " ORDER BY START_TIME ASC;"]
    created = []   # (kind, schema, name, statement position), any CREATE TABLE / VIEW of the tag
    for m in re.finditer(r'(?i)\bCREATE\s+(?:OR\s+REPLACE\s+)?(?:TRANSIENT\s+)?(?:SECURE\s+)?(TABLE|VIEW)\s+(?:IF\s+NOT\s+EXISTS\s+)?'
                         r'(?:\w+\.)?(\w+)\.(\w+)', code):
        key = (m.group(2).upper(), m.group(3).upper())
        if key not in [(s, n) for _, s, n, _ in created]:
            created.append((m.group(1).upper(), *key, m.start()))
    if created:
        out += ["", "-- 2. Objetos creados por el tag: todos deben existir (FALTA = 0)",
                "SELECT o.TABLE_SCHEMA, o.TABLE_NAME, o.TIPO, IFF(t.TABLE_NAME IS NULL, 1, 0) AS FALTA",
                "FROM (VALUES", ",\n".join(f"    ('{s}', '{n}', '{k}')" for k, s, n, _ in created),
                ") o (TABLE_SCHEMA, TABLE_NAME, TIPO)",
                f"LEFT JOIN {db}.INFORMATION_SCHEMA.TABLES t ON t.TABLE_SCHEMA = o.TABLE_SCHEMA AND t.TABLE_NAME = o.TABLE_NAME",
                "ORDER BY FALTA DESC, o.TABLE_SCHEMA, o.TABLE_NAME;"]
    if jobs:
        out += ["", "-- 3. Altas en CAP_TECH_ETL_JOB_MASTER: un registro por job (N_REGISTROS = 1)",
                "SELECT j.ID_PROJECT, j.DS_SOURCE, j.DS_JOB_NAME, COUNT(m.DS_JOB_NAME) AS N_REGISTROS",
                "FROM (VALUES", ",\n".join(f"    ('{p}', '{s}', '{j}')" for p, s, j in jobs),
                ") j (ID_PROJECT, DS_SOURCE, DS_JOB_NAME)",
                f"LEFT JOIN {db}.CAP_TECH.CAP_TECH_ETL_JOB_MASTER m",
                "  ON m.ID_PROJECT = j.ID_PROJECT AND m.DS_SOURCE = j.DS_SOURCE AND m.DS_JOB_NAME = j.DS_JOB_NAME",
                "GROUP BY 1, 2, 3 ORDER BY 1, 2, 3;"]
    if updates:
        out += ["", "-- 4. Jobs modificados en CAP_TECH_ETL_JOB_MASTER: deben tener los valores del tag"]
    for u in updates:
        cols = [c for c in dict.fromkeys(u['columns']) if c != 'DS_JOB_NAME' and not c.startswith('DT_')]
        # A renamed job no longer matches the tag's WHERE (it names the old job): look it up by its new name
        new_name = u['new'].get('DS_JOB_NAME')
        where = f"DS_JOB_NAME = '{new_name}'" if new_name else u['where']
        out.append(f"SELECT DS_JOB_NAME{''.join(', ' + c for c in cols)} FROM {db}.CAP_TECH.CAP_TECH_ETL_JOB_MASTER WHERE {where};")
    views = [(s, n, statement_at(pos)) for k, s, n, pos in created if k == 'VIEW']
    checks = [q for q in (view_check(db, s, n, st) for s, n, st in views if s == 'CAP_DM') if q]
    if checks:
        out += ["", "-- 5. Vistas de DM: PK y clave de negocio sin duplicados ni nulos, AUDIT_LOAD_DATE sin nulos (todo debe ser 0 salvo N_FILAS)",
                "\nUNION ALL\n".join(checks) + ";"]
    counted = [(s, n) for s, n, st in views if not (s == 'CAP_DM' and view_check(db, s, n, st))]
    if counted:
        out += ["", "-- 6. Vistas: se pueden consultar y devuelven filas",
                "\nUNION ALL\n".join(f"SELECT '{s}.{n}' AS VISTA, COUNT(*) AS N_FILAS FROM {db}.{s}.{n}" for s, n in counted) + ";"]
    return "\n".join(out)

validation_generated = not validation
if validation_generated:
    validation = build_validation(args.database)
    print("[WARN] The deployment script has no validation section: VALIDATION script generated from the deployment (review it).")

rb = [f"USE DATABASE {args.database};", "USE ROLE CDH_DEVELOPER;", f"ALTER SESSION SET QUERY_TAG='{tag_name}_ROLLBACK';", ""]
pre = [o for o in objects if (o[1], o[2]) in existing]
if pre:
    rb += [f"-- ATENCION: {len(pre)} objetos ya existian en {args.database} antes del tag: restaurarlos con Time Travel en lugar de borrarlos:"]
    rb += [f"--   CREATE OR REPLACE TABLE {s}.{n} CLONE {s}.{n} BEFORE(STATEMENT => '<query_id del CREATE del tag>');" for k, s, n in pre]
    rb.append("")
rb += ["-- Altas en CAP_TECH_ETL_JOB_MASTER"]
if not jobs_by_source:
    rb += ["-- (el tag no da de alta jobs en CAP_TECH_ETL_JOB_MASTER)"]
for (project, source), job_list in jobs_by_source.items():
    rb += [f"DELETE FROM CAP_TECH.CAP_TECH_ETL_JOB_MASTER WHERE ID_PROJECT = '{project}' AND DS_SOURCE = '{source}' AND DS_JOB_NAME IN ("]
    rb += [f"    '{j}'" + (',' if i < len(job_list) - 1 else ');') for i, j in enumerate(job_list)]
for u in updates:
    rb += ["", f"-- Modificacion de jobs existentes en CAP_TECH_ETL_JOB_MASTER ({u['where']}): valores previos leidos de {args.database}"]
    if not u['rows']:
        rb += [f"-- ATENCION: ningun job de {args.database} cumple la condicion: el UPDATE del tag no cambia nada aqui."]
        continue
    if len(u['rows']) > 1:
        rb += [f"-- ATENCION: {len(u['rows'])} jobs cumplen la condicion: se restauran uno a uno por DS_JOB_NAME."]
    for r in u['rows']:
        if u['restore'] and all(r[c] == u['new'].get(c) for c in u['restore']):
            rb += [f"-- ATENCION: {r['DS_JOB_NAME']} ya tiene en {args.database} los valores del tag (el tag ya se ejecuto?):",
                   "--   el valor previo no se puede leer; recuperarlo con Time Travel (AT/BEFORE) sobre CAP_TECH_ETL_JOB_MASTER."]
            continue
        sets = [f"{c} = " + ("NULL" if r[c] is None else "'" + str(r[c]).replace("'", "''") + "'") for c in u['restore']]
        sets += [f"{c} = convert_timezone('America/Los_Angeles', 'UTC', (current_timestamp()))" for c in u['columns'] if c.startswith('DT_')]
        rb += [f"UPDATE CAP_TECH.CAP_TECH_ETL_JOB_MASTER SET {', '.join(sets)} WHERE DS_JOB_NAME = '{r['DS_JOB_NAME']}';"]
views = [o for o in objects if o[0] == 'SECURE VIEW' and (o[1], o[2]) not in existing]
# Each view is dropped with the role that creates it: DM views always belong to RELEASE_MANAGER; any other view
# (DWH PIT / PIT LINK, business schemas such as FINANCE) takes the USE ROLE active where the deployment creates it,
# and CDH_DEVELOPER when the script does not say
uses = [(m.start(), m.group(1).upper()) for m in re.finditer(r'(?i)\bUSE\s+ROLE\s+(\w+)', code)]
created_with = {}
for m in re.finditer(r'CREATE OR REPLACE SECURE VIEW (\w+)\.(\w+)', code):
    active = [role for pos, role in uses if pos < m.start()]
    created_with[(m.group(1), m.group(2))] = active[-1] if active else 'CDH_DEVELOPER'
def view_role(schema, name):
    return 'RELEASE_MANAGER' if schema == 'CAP_DM' else created_with.get((schema, name), 'CDH_DEVELOPER')
rb += ["", "-- Vistas de DM y de negocio", "USE ROLE RELEASE_MANAGER;"]
rb += [f"DROP VIEW IF EXISTS {s}.{n};" for _, s, n in views if view_role(s, n) == 'RELEASE_MANAGER']
rb += ["", "-- Vistas de DWH (PIT, PIT LINK)", "USE ROLE CDH_DEVELOPER;"]
rb += [f"DROP VIEW IF EXISTS {s}.{n};" for _, s, n in views if view_role(s, n) == 'CDH_DEVELOPER']
other_roles = sorted({view_role(s, n) for _, s, n in views} - {'RELEASE_MANAGER', 'CDH_DEVELOPER'})
for role in other_roles:
    rb += ["", f"-- Vistas creadas con {role}", f"USE ROLE {role};"]
    rb += [f"DROP VIEW IF EXISTS {s}.{n};" for _, s, n in views if view_role(s, n) == role]
if other_roles:
    rb += ["", "USE ROLE CDH_DEVELOPER;"]
rb += ["", "-- Tablas (DM, DWH, HIST, ODS, STA)"]
order = {'CAP_DM': 0, 'CAP_DWH': 1, 'CAP_HIST': 2, 'CAP_ODS': 3, 'CAP_STA': 4}
tables = [o for o in objects if o[0] == 'TABLE' and (o[1], o[2]) not in existing]
rb += [f"DROP TABLE IF EXISTS {s}.{n};" for _, s, n in sorted(tables, key=lambda o: order.get(o[1], 9))]
rb += ["", "ALTER SESSION UNSET QUERY_TAG;"]
rollback = "\n".join(rb)

# The three scripts are saved as .sql files and attached to the Word file (not pasted as text)
scripts = {}
for row, kind, content in [(13, 'DEPLOYMENT', tag_body), (14, 'VALIDATION', validation), (15, 'ROLLBACK', rollback)]:
    if not content.strip():
        sys.exit(f"The {kind} script came out empty: nothing written")
    path = os.path.join(out_dir, f'{kind}_{jira_key}.sql')
    with open(path, 'w', encoding='utf-8') as f:
        f.write(content.rstrip() + '\n')
    scripts[row] = path

# ---------------------------------------------------------------- XML helpers (template formatting: Calibri 9pt)
BULLET_NUM = 90
def run(text, size=18, bold=False):
    rpr = f'<w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>{"<w:b/>" if bold else ""}<w:sz w:val="{size}"/><w:szCs w:val="{size}"/><w:lang w:val="es-ES"/></w:rPr>'
    parts = text.split('\t')
    xml = ''.join(f'<w:r>{rpr}{"<w:tab/>" if i else ""}<w:t xml:space="preserve">{escape(p)}</w:t></w:r>' for i, p in enumerate(parts))
    return xml

def para(text='', size=18, bullet=False, compact=False):
    ppr = '<w:pPr>'
    if bullet:
        ppr += f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{BULLET_NUM}"/></w:numPr>'
    ppr += '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' if compact or bullet else ''
    # The template's paragraph style is justified, which stretches SQL lines and table names
    ppr += '<w:jc w:val="left"/>'
    ppr += f'<w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:pPr>'
    return f'<w:p>{ppr}{run(text, size) if text else ""}</w:p>'

def placeholder(row):
    # Replaced by the embedded .sql file in attach_scripts.ps1
    return para(f'[[ATTACH:{row}]]')

values = {
    0: para(summary),
    1: para(jira_key),
    2: para(args.author),
    3: para(datetime.date.today().strftime('%d/%m/%Y')),
    4: ''.join(para(l) for l in description.split('\n') if l.strip()) or para(),
    6: ''.join(para(t, bullet=True) for t in affected),
    11: ''.join(para(d, bullet=True) for d in dictionaries) if dictionaries else None,
    13: placeholder(13),
    14: placeholder(14),
    15: placeholder(15),
    17: para(tag_name),
}

# ---------------------------------------------------------------- Edit the template
work = args.output + '.tmp'
shutil.rmtree(work, ignore_errors=True)
with zipfile.ZipFile(args.template) as z:
    z.extractall(work)
for root, dirs, files in os.walk(work):
    for name in files + dirs:
        if os.path.islink(os.path.join(root, name)):
            os.remove(os.path.join(root, name))

doc_path = os.path.join(work, 'word', 'document.xml')
doc = open(doc_path, encoding='utf-8').read()
start = doc.index('<w:tbl>'); end = doc.index('</w:tbl>', start) + len('</w:tbl>')
table = doc[start:end]

# Fit the first table to the text width (page 11906 - margins 2 x 1701 = 8504), like the other tables (8494)
table = table.replace('<w:tblW w:w="9918" w:type="dxa"/>', '<w:tblW w:w="8494" w:type="dxa"/>')
table = table.replace('<w:gridCol w:w="7371"/>', '<w:gridCol w:w="5947"/>')
table = table.replace('<w:tcW w:w="7371" w:type="dxa"/>', '<w:tcW w:w="5947" w:type="dxa"/>')

rows = re.findall(r'<w:tr\b.*?</w:tr>', table, re.S)
new_rows = []
for i, row in enumerate(rows):
    content = values.get(i)
    if content:
        cells = re.findall(r'<w:tc>.*?</w:tc>', row, re.S)
        value_cell = cells[1]
        tcpr = re.search(r'<w:tcPr>.*?</w:tcPr>', value_cell, re.S).group(0)
        row = row.replace(value_cell, f'<w:tc>{tcpr}{content}</w:tc>')
    new_rows.append(row)
for old, new in zip(rows, new_rows):
    table = table.replace(old, new, 1)
doc = doc[:start] + table + doc[end:]
open(doc_path, 'w', encoding='utf-8').write(doc)

# Bullet list definition for the affected tables
num_path = os.path.join(work, 'word', 'numbering.xml')
num = open(num_path, encoding='utf-8').read()
abstract = (f'<w:abstractNum w:abstractNumId="{BULLET_NUM}"><w:multiLevelType w:val="hybridMultilevel"/>'
            '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val=""/><w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="284" w:hanging="227"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr></w:lvl></w:abstractNum>')
num = num.replace('<w:num ', abstract + '<w:num ', 1)
num = num.replace('</w:numbering>', f'<w:num w:numId="{BULLET_NUM}"><w:abstractNumId w:val="{BULLET_NUM}"/></w:num></w:numbering>')
open(num_path, 'w', encoding='utf-8').write(num)

if os.path.exists(args.output):
    os.remove(args.output)
with zipfile.ZipFile(args.template) as src, zipfile.ZipFile(args.output, 'w', zipfile.ZIP_DEFLATED) as dst:
    # Same entry order as the template; [Content_Types].xml first
    for item in src.infolist():
        dst.write(os.path.join(work, item.filename), item.filename)
shutil.rmtree(work)

# Embed the .sql files as attachments (OLE packages) through Word
attach = [f"{row}={path}" for row, path in scripts.items()]
result = subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', os.path.join(SKILL_DIR, 'attach_scripts.ps1'),
                         '-Docx', args.output, '-Attachments', ';'.join(attach)], capture_output=True, text=True)
print(result.stdout.strip())
if result.returncode != 0:
    sys.exit(f"Attaching the scripts failed:\n{result.stderr}")
attached = re.search(r'^Attachments in document: (\d+)$', result.stdout, re.M)
if not attached or int(attached.group(1)) < len(scripts):
    sys.exit(f"The Word file should have {len(scripts)} attached scripts and has {attached.group(1) if attached else '?'}")
for path in scripts.values():
    if os.path.getsize(path) < 3:
        sys.exit(f"{path} is empty")

print(f"Jira {jira_key}: summary='{summary}'")
print(f"Tag {tag_name}; DM tables {len(dm_tables)}; dictionaries {dictionaries or 'none'}; ETL jobs {len(job_names)}; objects already in {args.database}: {len(pre)}")
print(f"Written {args.output}")
