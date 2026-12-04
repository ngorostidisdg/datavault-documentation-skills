"""
Technical & Functional document (Word) of a CAP_DM entity.

  extract: reads the DM view, its filters, calculated fields, RLS and masking
           policies from Snowflake (your own user) and writes a JSON spec.
  build:   fills the Word template (assets/ENTITY_TEMPLATE.docx) from the spec.
"""
import os
import re
import json
import zipfile
import argparse
import datetime
import tempfile
import subprocess
from xml.sax.saxutils import escape
from sqlglot import parse_one, exp
from snowflake.snowpark import Session

SKILL_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(SKILL_DIR, 'assets', 'ENTITY_TEMPLATE.docx')
DEFAULT_AUTHOR = 'Nicolás Gorostidi González'
# Working spec (with the view and DM SQL): temporary, out of the project; only the Word goes to out/
SPEC_DIR = os.path.join(tempfile.gettempdir(), 'cap-entity-doc')

# Funciones que solo convierten / limpian una columna: no son "campos calculados"
CONVERSIONS = {
    'CAST', 'TRY_CAST', 'TO_NUMBER', 'TRY_TO_NUMBER', 'TO_NUMERIC', 'TO_DECIMAL',
    'TRY_TO_DECIMAL', 'TO_VARCHAR', 'TO_CHAR', 'TO_DATE', 'TRY_TO_DATE', 'TO_TIMESTAMP',
    'TO_TIMESTAMP_NTZ', 'TRY_TO_TIMESTAMP', 'TO_BOOLEAN', 'TRY_TO_BOOLEAN',
    'TRIM', 'LTRIM', 'RTRIM', 'UPPER', 'LOWER', 'TS_OR_DS_TO_DATE', 'STR_TO_TIME',
}
# Condiciones / tablas que implementan seguridad dentro de la vista
SECURITY_FUNCS_RE = re.compile(r'CURRENT_ROLE|CURRENT_ACCOUNT|CURRENT_USER|IS_ROLE_IN_SESSION|USER_ROLE', re.I)
SECURITY_TABLES_RE = re.compile(r'SECURITY_ACCESS|AAD_ROLES', re.I)
DB = 'CAP_PRO'   # base de datos documentada (--database; CAP_DEV para entidades aun en desarrollo)


# ---------------------------------------------------------------- Snowflake
def snowflake_session(database='CAP_PRO'):
    """Session with your own Snowflake user from config/snw_user.json (SSO, externalbrowser) and its secondary roles."""
    with open('config/snw_user.json') as f:
        c = json.load(f)
    c['database'] = database
    session = Session.builder.configs(c).create()
    session.sql("USE SECONDARY ROLES ALL").collect()
    session.sql(f"USE WAREHOUSE {c['warehouse']}").collect()
    return session


# ---------------------------------------------------------------- SQL parsing
def parse_sql(sql_text):
    """INSERT/CREATE TABLE AS of the master or a view DDL (the CREATE VIEW header is dropped)."""
    text = sql_text.strip().rstrip(';')
    m = re.match(r'(?is)^\s*create\b.*?\bview\b.*?\bas\b\s*(?=\(?\s*(?:with|select)\b)', text)
    if m:
        text = text[m.end():]
    return parse_one(text, read='snowflake')


def primary_select(parsed):
    """Main SELECT of the statement (not the ones inside CTEs)."""
    if isinstance(parsed, exp.Select):
        return parsed
    for select in parsed.find_all(exp.Select):
        if select.find_ancestor(exp.CTE) is None:
            return select
    return None


def clean_sql(node):
    """SQL of a node in one line and without table aliases (S.ID_SITE -> ID_SITE)."""
    sql = node.sql(dialect='snowflake')
    sql = re.sub(r'\b[A-Za-z_][A-Za-z0-9_]*\.(?=[A-Za-z_"])', '', sql)
    return re.sub(r'\s+', ' ', sql).strip()


def func_name(node):
    return (node.name if isinstance(node, exp.Anonymous) else node.sql_name()).upper()


def is_plain_column(node):
    """Column, or a conversion of a single column (CAST, TRY_TO_NUMBER, TRIM...)."""
    while True:
        if isinstance(node, exp.Column):
            return not isinstance(node.this, exp.Star)
        if isinstance(node, (exp.Paren, exp.Cast, exp.TryCast)):
            node = node.this
            continue
        if isinstance(node, exp.Func) and func_name(node) in CONVERSIONS:
            return len(list(node.find_all(exp.Column))) == 1
        return False


def calculated_fields(select, source):
    out = []
    for e in select.expressions:
        if isinstance(e, exp.Star) or (isinstance(e, exp.Column) and isinstance(e.this, exp.Star)):
            continue
        node = e.this if isinstance(e, exp.Alias) else e
        if is_plain_column(node):
            continue
        out.append({'field': e.alias_or_name.upper().strip('"'), 'definition': clean_sql(node),
                    'comment': '', 'source': source})
    return out


def and_conditions(node):
    """Top-level AND terms of a condition."""
    if node is None:
        return []
    node = node.this if isinstance(node, (exp.Where, exp.Qualify)) else node
    if isinstance(node, exp.Paren) and isinstance(node.this, exp.And):
        node = node.this
    if isinstance(node, exp.And):
        return and_conditions(node.this) + and_conditions(node.expression)
    return [node]


# ---------------------------------------------------------------- extract
def find_view(session, target_table, entity, view_override):
    """CAP_DM view whose main FROM is the DM table (CAP_DM_SITE_TMP -> SITE, CAP_DM_AAD_GROUP_TMP -> GROUP_AAD)."""
    rows = session.sql(
        f"SELECT TABLE_NAME, VIEW_DEFINITION FROM {DB}.CAP_TECH.DDL_VIEWS "
        f"WHERE VIEW_DEFINITION ILIKE '%{target_table}%' "
        f"UNION SELECT TABLE_NAME, VIEW_DEFINITION FROM {DB}.INFORMATION_SCHEMA.VIEWS "   # vistas recientes
        f"WHERE TABLE_SCHEMA = 'CAP_DM' AND VIEW_DEFINITION ILIKE '%{target_table}%'").collect()
    candidates = {}
    for name, ddl in rows:
        head = re.match(r'(?is)^\s*create\b.*?\bview\s+(?:"?\w+"?\.)?"?CAP_DM"?\."?(\w+)', ddl or '')
        if not head or not re.search(rf'(?i)\bFROM\s+(?:\w+\.)?(?:CAP_DM\.)?{target_table}\b', ddl):
            continue
        candidates[head.group(1).upper()] = ddl
    if view_override:
        key = view_override.upper()
        if key not in candidates:
            ddl = session.sql(f"SELECT VIEW_DEFINITION FROM {DB}.CAP_TECH.DDL_VIEWS WHERE TABLE_NAME ILIKE '{key}' "
                              f"UNION ALL SELECT VIEW_DEFINITION FROM {DB}.INFORMATION_SCHEMA.VIEWS "
                              f"WHERE TABLE_SCHEMA = 'CAP_DM' AND TABLE_NAME ILIKE '{key}' LIMIT 1").collect()
            return key, (ddl[0][0] if ddl else None)
        return key, candidates[key]
    if not candidates:
        print(f"[WARN] No CAP_DM view over {target_table} in DDL_VIEWS: the entity name is used as view.")
        return entity, None
    if entity in candidates:
        return entity, candidates[entity]
    if len(candidates) > 1:
        print(f"[WARN] Several CAP_DM views over {target_table}: {sorted(candidates)}; pass --view to choose.")
    name = min(candidates, key=lambda n: len(candidates[n]))
    return name, candidates[name]


def policies(session, view, target_table):
    """Row access and masking policies of the view and of the DM table."""
    refs = []
    for entity, domain in ((f'{DB}.CAP_DM.{view}', 'view'), (f'{DB}.CAP_DM.{target_table}', 'table')):
        try:
            refs += session.sql(
                f"SELECT POLICY_KIND, POLICY_SCHEMA, POLICY_NAME, REF_COLUMN_NAME, REF_ARG_COLUMN_NAMES "
                f"FROM TABLE({DB}.INFORMATION_SCHEMA.POLICY_REFERENCES("
                f"REF_ENTITY_NAME => '{entity}', REF_ENTITY_DOMAIN => '{domain}'))").collect()
        except Exception as e:
            print(f"[WARN] POLICY_REFERENCES of {entity}: {e}")
    rls, masking = [], []
    for kind, schema, name, column, args in refs:
        if kind == 'ROW_ACCESS_POLICY':
            cols = ', '.join(json.loads(args)) if args else ''
            body = ''
            try:
                desc = session.sql(f"DESCRIBE ROW ACCESS POLICY {DB}.{schema}.{name}").collect()
                body = re.sub(r'\s+', ' ', str(desc[0]['body'])).strip() if desc else ''
            except Exception:
                pass  # the user may not see the policy body
            rls.append({'role': name, 'definition': f'Row access policy on {cols}', 'logic': body})
        elif kind == 'MASKING_POLICY':
            masking.append({'field': column, 'policy': name})
    return rls, masking


def extract(args):
    today = datetime.date.today()
    entity = args.table.strip().upper()
    target_table = (args.target_table or f'CAP_DM_{entity}_TMP').upper()
    global DB
    DB = args.database.strip().upper()
    session = snowflake_session(DB)

    dm_rows = session.sql(
        f"SELECT DS_INSERT_QUERY FROM {DB}.CAP_TECH.CAP_TECH_ETL_JOB_MASTER "
        f"WHERE DS_TARGET_TABLE ILIKE '{target_table}' OR DS_TARGET_TABLE ILIKE '%.{target_table}' LIMIT 1").collect()
    dm_query = dm_rows[0][0] if dm_rows else None
    view, view_ddl = find_view(session, target_table, entity, args.view)
    rls, masking = policies(session, view, target_table)
    session.close()

    logics, calculated = [], []
    if view_ddl:
        vsel = primary_select(parse_sql(view_ddl))
        calculated += calculated_fields(vsel, 'VIEW')
        for cond in and_conditions(vsel.args.get('where')):
            if SECURITY_FUNCS_RE.search(cond.sql()):
                continue  # security filter: documented in RLS
            logics.append({'logic': clean_sql(cond), 'comment': '', 'source': 'VIEW'})
        security_joins = [j for j in vsel.args.get('joins') or []
                          if SECURITY_TABLES_RE.search(j.this.sql())]
        security_where = [clean_sql(c) for c in and_conditions(vsel.args.get('where'))
                          if SECURITY_FUNCS_RE.search(c.sql())]
        if security_joins:
            rls.append({
                'role': ', '.join(sorted({t.name.upper() for j in security_joins for t in j.this.find_all(exp.Table)})),
                'definition': ' AND '.join(clean_sql(j.args['on']) for j in security_joins if j.args.get('on')),
                'logic': ' AND '.join(security_where),
            })
    if dm_query:
        dsel = primary_select(parse_sql(dm_query))
        in_view = {c['field'] for c in calculated}
        calculated += [c for c in calculated_fields(dsel, 'DM') if c['field'] not in in_view]
        for key in ('where', 'qualify'):
            for cond in and_conditions(dsel.args.get(key)):
                logics.append({'logic': clean_sql(cond), 'comment': '', 'source': f'DM {key.upper()}'})
    else:
        print(f"[WARN] {target_table} has no DS_INSERT_QUERY in CAP_TECH_ETL_JOB_MASTER.")

    os.makedirs(SPEC_DIR, exist_ok=True)
    stem = f'{view.lower()} {today:%Y%m%d}'
    spec = {
        'entity': entity,
        'view': view,
        'target_table': target_table,
        'author': args.author,
        'release_date': f'{today:%d/%m/%Y}',
        'excel_name': f'{stem}.xlsx',
        'output': os.path.abspath(os.path.join(args.output_dir, f'{stem}.docx')),
        'entity_description': f'This entity contains information regarding all {entity} records.',
        'logics': logics,
        'calculated_fields': calculated,
        'rls': rls,
        'masking': masking,
        'view_sql': view_ddl,
        'dm_sql': dm_query,
    }
    spec_path = os.path.join(SPEC_DIR, f'{view.lower()}_doc_spec.json')
    with open(spec_path, 'w', encoding='utf-8') as f:
        json.dump(spec, f, indent=2, ensure_ascii=False)
    print(f"View: CAP_DM.{view} | logics: {len(logics)} | calculated fields: {len(calculated)} | "
          f"RLS: {len(rls)} | masking: {len(masking)}")
    print(f"Spec: {os.path.abspath(spec_path)}")


# ---------------------------------------------------------------- Word XML
PARA_RE = re.compile(r'<w:p[ >].*?</w:p>', re.S)
RUN_RE = re.compile(r'<w:r[ >].*?</w:r>', re.S)
ROW_RE = re.compile(r'<w:tr[ >].*?</w:tr>', re.S)
CELL_RE = re.compile(r'<w:tc>.*?</w:tc>', re.S)


def xml_text(xml):
    return ''.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)</w:t>', xml))


def set_para_text(p, text):
    """Paragraph with a single run holding text; keeps pPr, bookmarks and the first run's format."""
    run = RUN_RE.search(p)
    rpr = re.search(r'<w:rPr>.*?</w:rPr>', run.group(0)) if run else None
    if rpr is None:
        ppr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S)
        rpr = re.search(r'<w:rPr>.*?</w:rPr>', ppr.group(0)) if ppr else None
    p = re.sub(r'<w:proofErr[^>]*/>', '', RUN_RE.sub('', p))
    new_run = f'<w:r>{rpr.group(0) if rpr else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'
    return p[:p.rfind('</w:p>')] + new_run + '</w:p>'


def replace_para(xml, match, text):
    """Rewrites the first paragraph whose text satisfies match(text)."""
    for m in PARA_RE.finditer(xml):
        p = m.group(0)
        if 'txbxContent' not in p and match(xml_text(p)):
            return xml[:m.start()] + set_para_text(p, text) + xml[m.end():]
    raise ValueError('Paragraph not found in the template')


def tables(xml):
    """(start, end) of every top-level w:tbl."""
    out, depth, start = [], 0, None
    for m in re.finditer(r'<w:tbl>|</w:tbl>', xml):
        if m.group(0) == '<w:tbl>':
            start = m.start() if depth == 0 else start
            depth += 1
        else:
            depth -= 1
            if depth == 0:
                out.append((start, m.end()))
    return out


def set_cell_text(tc, text):
    paras = list(PARA_RE.finditer(tc))
    first = paras[0]
    tc = tc[:first.start()] + set_para_text(first.group(0), text) + tc[first.end():]
    for m in reversed(list(PARA_RE.finditer(tc))[1:]):  # one paragraph per cell
        tc = tc[:m.start()] + tc[m.end():]
    return tc


def fill_table(xml, header, rows, template_row=1):
    """Replaces the data rows of the table whose text starts with header by clones of template_row."""
    for s, e in tables(xml):
        tbl = xml[s:e]
        if not xml_text(tbl).startswith(header):
            continue
        if not rows:
            return xml  # nothing to document: the table stays as in the template
        trs = list(ROW_RE.finditer(tbl))
        template = re.sub(r' w14:(?:paraId|textId)="[^"]*"', '', trs[template_row].group(0))
        new_rows = []
        for values in rows:
            cells = list(CELL_RE.finditer(template))
            row = template
            for m, value in reversed(list(zip(cells, values))):
                row = row[:m.start()] + set_cell_text(m.group(0), value or '') + row[m.end():]
            new_rows.append(row)
        tbl = tbl[:trs[1].start()] + ''.join(new_rows) + tbl[trs[-1].end():]
        return xml[:s] + tbl + xml[e:]
    raise ValueError(f'Table "{header}" not found in the template')


def remove_broken_toc_entries(xml):
    """Index entries pointing to sections the body does not have (2.1.2, 4.2 in the template): Word shows them as 'Error! Bookmark not defined.'"""
    bookmarks = set(re.findall(r'<w:bookmarkStart [^>]*w:name="([^"]+)"', xml))
    for m in reversed(list(PARA_RE.finditer(xml))):
        p = m.group(0)
        anchors = re.findall(r'w:anchor="(_Toc\d+)"', p)
        balanced = p.count('w:fldCharType="begin"') == p.count('w:fldCharType="end"')
        if anchors and balanced and not any(a in bookmarks for a in anchors):
            xml = xml[:m.start()] + xml[m.end():]
    return xml


def remove_embedded_objects(xml):
    """Drops the paragraphs with OLE objects (the validation Word of 5.2); returns (xml, relationship ids)."""
    rids = []
    for m in reversed(list(PARA_RE.finditer(xml))):
        if '<w:object' in m.group(0):
            rids += re.findall(r'r:id="([^"]+)"', m.group(0))
            xml = xml[:m.start()] + xml[m.end():]
    return xml, rids


def build(args):
    with open(args.spec, encoding='utf-8') as f:
        spec = json.load(f)
    entity, view = spec['entity'], spec['view']
    date = datetime.datetime.strptime(spec['release_date'], '%d/%m/%Y').date()
    output = args.output or spec['output']
    empty = [c['field'] for c in spec['calculated_fields'] if not c.get('comment')]
    empty += [l['logic'] for l in spec['logics'] if not l.get('comment')]
    if empty:
        print(f"[WARN] {len(empty)} rows without comment in the spec: {empty[:5]}...")

    with zipfile.ZipFile(args.template) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    doc = parts['word/document.xml'].decode('utf-8')

    doc = replace_para(doc, lambda t: re.fullmatch(r'\S+ model', t.strip()) is not None, f'{entity} model')
    doc = replace_para(doc, lambda t: t.startswith('This document describes the'),
                       f'This document describes the {entity} entity to be created in Cellnex Data Hub (CDH).')
    doc = replace_para(doc, lambda t: t.startswith('This entity contains'), spec['entity_description'])
    doc = replace_para(doc, lambda t: '.xlsx' in t,
                       f'“{spec["excel_name"]}” contains both the model and the dictionary code sets used in this model.')
    doc = replace_para(doc, lambda t: t.endswith('contains the fields used in this model.'),
                       f'“{view}” contains the fields used in this model.')

    doc = fill_table(doc, 'Logic / Filter', [[l['logic'], l['comment']] for l in spec['logics']])
    doc = fill_table(doc, 'KPIs/Fields', [[c['field'], c['definition'], c['comment']] for c in spec['calculated_fields']])
    doc = fill_table(doc, 'RLS Role', [[r['role'], r['definition'], r['logic']] for r in spec['rls']])
    doc = fill_table(doc, 'FieldMasking Policy', [[m['field'], m['policy']] for m in spec['masking']])
    doc = fill_table(doc, 'Ver.', [['1.0', f'{date:%d / %m / %Y}', 'Document creation', '']])

    doc = remove_broken_toc_entries(doc)
    doc, rids = remove_embedded_objects(doc)
    rels = parts['word/_rels/document.xml.rels'].decode('utf-8')
    for rid in set(rids):
        target = re.search(rf'<Relationship Id="{rid}"[^>]*Target="([^"]+)"[^>]*/>', rels)
        if target:
            parts.pop('word/' + target.group(1), None)
            rels = rels.replace(target.group(0), '')
    parts['word/_rels/document.xml.rels'] = rels.encode('utf-8')
    parts['word/document.xml'] = doc.encode('utf-8')

    # Footer: release date (today) and author; the rest stays as in the template
    for name in [n for n in parts if re.match(r'word/footer\d+\.xml$', n)]:
        footer = parts[name].decode('utf-8')
        if 'Release date' not in xml_text(footer):
            continue
        footer = replace_para(footer, lambda t: re.fullmatch(r'\d{2}/\d{2}/\d{4}', t.strip()) is not None,
                              f'{date:%d/%m/%Y}')
        row = next(m for m in ROW_RE.finditer(footer) if 'Created by:' in xml_text(m.group(0)))
        last_cell = list(CELL_RE.finditer(row.group(0)))[-1]
        new_row = row.group(0)[:last_cell.start()] + set_cell_text(last_cell.group(0), spec['author']) \
            + row.group(0)[last_cell.end():]
        parts[name] = (footer[:row.start()] + new_row + footer[row.end():]).encode('utf-8')

    leftovers = [n for n in parts if n.endswith('.xml') and 'NMT' in xml_text(parts[n].decode('utf-8', 'ignore'))]
    if leftovers:
        print(f"[WARN] Template text 'NMT' still in {leftovers}")

    os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
    with zipfile.ZipFile(args.template) as src, zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            if info.filename in parts:
                dst.writestr(info, parts[info.filename])
    if not args.no_word:
        update_toc(os.path.abspath(output))
    print(f"Word: {os.path.abspath(output)}")


def update_toc(path):
    """Regenerates the index with Word (the template's cached index has stale numbering and page numbers)."""
    script = (
        "$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0; "
        "try { $d = $w.Documents.Open($env:ENTITY_DOC_PATH); "
        "foreach ($t in $d.TablesOfContents) { $t.Update() }; $d.Save(); $d.Close() } finally { $w.Quit() }"
    )
    result = subprocess.run(['powershell', '-NoProfile', '-NonInteractive', '-Command', script],
                            env={**os.environ, 'ENTITY_DOC_PATH': path}, capture_output=True, text=True)
    if result.returncode != 0:
        print(f"[WARN] Index not updated with Word (update it in Word: F9 on the index): {result.stderr.strip()[:300]}")


parser = argparse.ArgumentParser(description="Technical & Functional document (Word) of a CAP_DM entity.")
sub = parser.add_subparsers(dest='command', required=True)
p_ext = sub.add_parser('extract', help='Read the entity from Snowflake and write the JSON spec')
p_ext.add_argument('--table', required=True, help='Entity without prefix/suffix, e.g. SITE, AAD_GROUP')
p_ext.add_argument('--target-table', help='DM table (default CAP_DM_<TABLE>_TMP)')
p_ext.add_argument('--view', help='CAP_DM view (default: the view over the DM table)')
p_ext.add_argument('--author', default=DEFAULT_AUTHOR)
p_ext.add_argument('--output-dir', default='out', help='Folder of the Word (default out)')
p_ext.add_argument('--database', default='CAP_PRO', help='Database to document (default CAP_PRO; CAP_DEV for entities still in development)')
p_build = sub.add_parser('build', help='Fill the Word template from the spec')
p_build.add_argument('--spec', required=True)
p_build.add_argument('--template', default=DEFAULT_TEMPLATE)
p_build.add_argument('--output', help='Word file (default: the spec "output")')
p_build.add_argument('--no-word', action='store_true', help='Do not open Word to regenerate the index')
args = parser.parse_args()
extract(args) if args.command == 'extract' else build(args)
