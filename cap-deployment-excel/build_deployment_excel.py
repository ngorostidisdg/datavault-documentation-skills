"""Fill the CAP change-request Excel (EXCEL-SUBIDA) from a release tag and its Jira issue. Snowflake access is read-only.

The workbook has form controls, a WMF image and data-validation extensions that openpyxl would drop,
so the cells are edited directly in the sheet XML and every other part of the file is copied untouched.
"""
import os
import re
import sys
import json
import zipfile
import argparse
import datetime
from xml.sax.saxutils import escape
from snowflake.snowpark import Session

SKILL_DIR = os.path.dirname(os.path.abspath(__file__))
SHEET_GENERAL = 'xl/worksheets/sheet2.xml'   # Datos generales
SHEET_TASKS = 'xl/worksheets/sheet3.xml'     # Tareas
STYLES = 'xl/styles.xml'
NOT_IMPLEMENTED = 'No one may access the information stored in these fields.'
CHANGE_REASON = 'Change requested by corporate users to improve production data'
VALIDATION_TASK = 'Launch Validation Script'
TASK_START, TASK_END = datetime.time(9, 0), datetime.time(9, 30)
DATETIME_FORMAT = 'dd/mm/yyyy hh:mm'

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

def parse_date(text):
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y'):
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise argparse.ArgumentTypeError(f"Invalid date '{text}' (use dd/mm/yyyy)")

parser = argparse.ArgumentParser(description="Fill the CAP change-request Excel from a release tag and its Jira issue.")
parser.add_argument('--tag-file', required=True,
                    help='Deployment script (.sql). A release tag worksheet with ALTER SESSION SET QUERY_TAG also works')
parser.add_argument('--tag', help='Tag CICD name with its version (cdm-9179_v8); default: the QUERY_TAG of the script')
parser.add_argument('--jira-key', help='CDM-XXXXX; derived from the tag name when omitted')
parser.add_argument('--request-date', type=parse_date, default=datetime.date.today(), help='2.1 Fecha de la solicitud del cambio (default: today)')
parser.add_argument('--deploy-date', type=parse_date, help='2.2 Propuesta prevista implantación (default: PRO, Friday of the request week; otherwise the request date)')
parser.add_argument('--environment', default='PRO', help='2.3 Entorno (default: PRO)')
parser.add_argument('--author', default='Nicolas Gorostidi', help='Solicitante, contacto técnico and validador técnico')
parser.add_argument('--author-email', default='nicolas.gorostidi@sdggroup.com')
parser.add_argument('--cellnex-owner', default='Raúl Caro', help='Responsable Cellnex')
parser.add_argument('--template', default=os.path.join(SKILL_DIR, 'assets', 'EXCEL-SUBIDA.xlsx'))
parser.add_argument('--output', help='Excel file (default: EXCEL_SUBIDA_<KEY>.xlsx next to the tag)')
args = parser.parse_args()
if not args.deploy_date:
    # Production releases go on the Friday of the request week (Monday to Sunday)
    is_pro = args.environment.strip().upper() == 'PRO'
    args.deploy_date = args.request_date + datetime.timedelta(days=4 - args.request_date.weekday()) if is_pro else args.request_date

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
out_dir = os.path.dirname(os.path.abspath(args.tag_file))
args.output = os.path.abspath(args.output or os.path.join(out_dir, f'EXCEL_SUBIDA_{jira_key}.xlsx'))

# ---------------------------------------------------------------- Jira (read-only)
session = snowflake_session()
fields = {r['DS_FIELDNAME']: r['DS_FIELDVALUE'] for r in session.sql(
    f"SELECT DS_FIELDNAME, DS_FIELDVALUE FROM EXTERNAL_SOURCES.JIRA_PRO.ODS_ISSUES "
    f"WHERE ID_KEY = '{jira_key}' AND FT_DEPTH = 1 AND DS_LASTFIELDNAME IN ('summary', 'description')").collect()}
summary = (fields.get('ISSUES.FIELDS.summary') or '').strip()
description = (fields.get('ISSUES.FIELDS.description') or '').strip()
if not summary:
    sys.exit(f"{jira_key} not found in EXTERNAL_SOURCES.JIRA_PRO.ODS_ISSUES")

# ---------------------------------------------------------------- Cell values
def excel_serial(d, t=None):
    days = (d - datetime.date(1899, 12, 30)).days
    return days + (t.hour * 60 + t.minute) / 1440 if t else days

class DateTime(float):
    """Serial date-time written with the dd/mm/yyyy hh:mm style added to styles.xml."""

general = {
    'C9': summary,                      # 1.1 Título
    'C10': 'CAP',                       # 1.2 Nombre de proyecto
    'C11': jira_key,                    # 1.3 ID Proyecto
    'C13': 'GLOBAL',                    # 1.5 País afectado
    'C14': CHANGE_REASON,               # 1.6 Motivo del cambio
    'C15': description,                 # 1.7 Descripción detallada del cambio
    'C16': NOT_IMPLEMENTED,             # 1.8 Consecuencia de la no implementación
    'C19': excel_serial(args.request_date),
    'C20': excel_serial(args.deploy_date),
    'C21': args.environment,
    'C33': args.author, 'I33': args.author_email,   # Solicitante
    'C34': args.author, 'I34': args.author_email,   # Contacto técnico
    'C35': args.author, 'I35': args.author_email,   # Validador técnico
    'C36': args.cellnex_owner,                      # Responsable Cellnex
}
start, end = DateTime(excel_serial(args.deploy_date, TASK_START)), DateTime(excel_serial(args.deploy_date, TASK_END))
tasks = {
    'C19': f'Execute TAG {tag_name}', 'D19': start, 'E19': end,     # 2.1 Tareas puesta en producción
    'C31': VALIDATION_TASK, 'D31': start, 'E31': end,               # 3.1 Tareas validación
}

def add_datetime_style(styles, base_style):
    """Append a copy of cell style <base_style> with the dd/mm/yyyy hh:mm format; return its index."""
    ids = [int(i) for i in re.findall(r'<numFmt numFmtId="(\d+)"', styles)]
    fmt_id = max(ids + [163]) + 1
    numfmt = f'<numFmt numFmtId="{fmt_id}" formatCode="{DATETIME_FORMAT}"/>'
    if '<numFmts' in styles:
        styles = re.sub(r'<numFmts count="(\d+)">', lambda m: f'<numFmts count="{int(m.group(1)) + 1}">', styles, count=1)
        styles = styles.replace('</numFmts>', numfmt + '</numFmts>', 1)
    else:
        styles = re.sub(r'(<styleSheet[^>]*>)', rf'\1<numFmts count="1">{numfmt}</numFmts>', styles, count=1)
    head, rest = styles.split('<cellXfs', 1)
    body, tail = rest.split('</cellXfs>', 1)
    xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', body, re.S)
    new_xf = re.sub(r'numFmtId="\d+"', f'numFmtId="{fmt_id}"', xfs[base_style], count=1)
    if 'applyNumberFormat' not in new_xf:
        new_xf = new_xf.replace('<xf ', '<xf applyNumberFormat="1" ', 1)
    body = re.sub(r' count="\d+"', f' count="{len(xfs) + 1}"', body, count=1) + new_xf
    return f'{head}<cellXfs{body}</cellXfs>{tail}', len(xfs)

def cell_style(xml, ref):
    m = re.search(rf'<c r="{ref}"[^>]*?\ss="(\d+)"', xml)
    return int(m.group(1)) if m else 0

def set_cells(xml, values, datetime_style=None):
    for ref, value in values.items():
        m = re.search(rf'<c r="{ref}"(?P<attrs>[^>]*?)(?:/>|>.*?</c>)', xml, re.S)
        if not m:
            sys.exit(f"Cell {ref} not found in the template")
        # Keep the cell style; drop the shared-string type and write the value inline
        style = re.search(r'\ss="\d+"', m.group('attrs'))
        style = style.group(0) if style else ''
        if isinstance(value, DateTime):
            style = f' s="{datetime_style}"'
        if isinstance(value, (int, float)):
            cell = f'<c r="{ref}"{style}><v>{value}</v></c>'
        else:
            cell = f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'
        xml = xml[:m.start()] + cell + xml[m.end():]
    return xml

# ---------------------------------------------------------------- Write the workbook
with zipfile.ZipFile(args.template) as src:
    # The task date cells have no date format: they get a copy of their own style with dd/mm/yyyy hh:mm
    tasks_xml = src.read(SHEET_TASKS).decode('utf-8')
    styles_xml, datetime_style = add_datetime_style(src.read(STYLES).decode('utf-8'), cell_style(tasks_xml, 'D19'))
    edited = {
        SHEET_GENERAL: set_cells(src.read(SHEET_GENERAL).decode('utf-8'), general),
        SHEET_TASKS: set_cells(tasks_xml, tasks, datetime_style),
        STYLES: styles_xml,
    }
    if os.path.exists(args.output):
        os.remove(args.output)
    with zipfile.ZipFile(args.output, 'w') as dst:
        for item in src.infolist():
            data = edited[item.filename].encode('utf-8') if item.filename in edited else src.read(item.filename)
            dst.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED)

print(f"Jira {jira_key}: '{summary}'")
print(f"Tag {tag_name}; request {args.request_date:%d/%m/%Y}; deploy {args.deploy_date:%d/%m/%Y} "
      f"{TASK_START:%H:%M}-{TASK_END:%H:%M}; environment {args.environment}")
print(f"Written {args.output}")
