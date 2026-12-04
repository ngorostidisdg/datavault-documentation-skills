---
name: cap-entity-doc
description: Builds the Cellnex CAP "Technical & Functional Document" (Word) of a CAP_DM entity from the template site_nmt (title "<ENTITY> model", executive summary, entity design, data model Excel name, entity-level logics, fields description, KPIs and other calculations, RLS, masking policies, change log, footer with author and release date), reading the CAP_DM view, the DM query of CAP_TECH_ETL_JOB_MASTER and the policies from Snowflake CAP_PRO with your own user. Use when the user asks for the entity document, "documento de entidad", "documento técnico/funcional", "Word de la entidad" or "technical & functional document" of SITE, WAREHOUSE, AAD_GROUP, etc.
---

# CAP entity Technical & Functional document

Run from the project root (it connects with your own Snowflake user from `config/snw_user.json`, SSO through the browser, `USE SECONDARY ROLES ALL`). Snowflake access is **read-only**. Needs Microsoft Word installed (it regenerates the index at the end).

Two steps, with your review in between:

```powershell
python "<this skill dir>\build_entity_doc.py" extract --table <ENTITY> [--target-table CAP_DM_<ENTITY>_TMP] [--view <VIEW>] [--author "Nicolás Gorostidi González"] [--output-dir out] [--database CAP_PRO]
# review / complete the spec it prints (%TEMP%\cap-entity-doc\<view>_doc_spec.json, see below)
python "<this skill dir>\build_entity_doc.py" build --spec "%TEMP%\cap-entity-doc\<view>_doc_spec.json" [--output file.docx] [--no-word]
```

Only the final Word is written in the project (`out\`); the working spec lives in the system temp folder. Do not create other files in the project.

- `--table`: entity without prefix/suffix (`SITE`, `PHASE`, `AAD_GROUP`). It goes in the title (`<ENTITY> model`) and the executive summary.
- The **view** is the `CAP_DM` view whose main `FROM` is the DM table, found in `<DB>.CAP_TECH.DDL_VIEWS` or, for views created after its last refresh, `<DB>.INFORMATION_SCHEMA.VIEWS` (it may have another name: `CAP_DM_AAD_GROUP_TMP` → `GROUP_AAD`). Pass `--view` when the script warns about several candidates.
- `--database` (default `CAP_PRO`): database everything is read from. Use `CAP_DEV` for an entity that is still only in development (the Development Assistant app always passes `CAP_DEV`).
- Author: the user running the skill (default Nicolás Gorostidi González). Release date: today.

## extract → `%TEMP%\cap-entity-doc\<view>_doc_spec.json`

The spec also carries the full SQL of the view (`view_sql`) and of the DM (`dm_sql`): read them before completing it. They are not used by `build`.

| Key | Filled by the script | You complete |
|---|---|---|
| `entity_description` | generic sentence | Rewrite like the template: `This entity contains information regarding all SITES from NMT.` (what the rows are + source system, e.g. AGORA, SAP, Azure AD). |
| `logics` | `WHERE` terms of the view (security ones excluded) and `WHERE` / `QUALIFY` of the DM main select | `comment`: short explanation, e.g. `(NOT COALESCE(DS_DELETED, FALSE))` → `Only phases that are not deleted are shown.` Drop rows that are not entity filters. |
| `calculated_fields` | every projection of the view and of the DM main select that is not a plain column or a conversion of one (CAST, TRY_TO_NUMBER, TRIM...); dictionary lookups (`D1.DS_CAP`) are not included | `comment` for every row, in the template's style: `This field shows the SITE's ID`, `This field shows the exact date when the temporary table is created at the level of Data Mart.` Keep the definition as extracted. |
| `rls` | row access policies (`POLICY_REFERENCES` of the view and the DM table, with the policy body when visible) and security implemented in the view (joins to `CAP_DM_SECURITY_ACCESS` / `CAP_DM_AAD_ROLES` and `CURRENT_ROLE()` / `CURRENT_ACCOUNT()` filters) | Summarise: `role` = policy or security table, `definition` = one short sentence (the column is narrow), `logic` = the rule in a readable form, e.g. `RLS_ID_MANAGING_COUNTRY` / `Row access policy on ID_MANAGING_COUNTRY` / `Users only see the managing countries of their AAD groups (GOV_DM_APP_RLS_Profiles); FULL sees everything; country accounts only see their country.` |
| `masking` | masking policies on columns (e.g. DNIs) | Nothing, unless it needs clarifying. |

Write the comments in English. An empty list leaves that table as in the template (empty rows). `build` warns about rows without comment.

## What build fills

- Cover: `<ENTITY> model`. Footer: release date = today, Created by = author; code, version 1.0, approver and the rest as in the template.
- 1 Executive summary: `This document describes the <ENTITY> entity to be created in Cellnex Data Hub (CDH).`
- 2.1.1 Entity design: `entity_description`.
- 3.1 Data model: `“<view lowercase> <YYYYMMDD>.xlsx” contains both the model and the dictionary code sets used in this model.` (its table stays as in the template).
- 3.2.1 Entity-level logics, 3.2.3 KPIs and other calculations, 4.1 RLS, 4.1.1 Masking: from the spec (rows cloned from the template row, same format).
- 3.2.2 Fields description: `“<VIEW>” contains the fields used in this model.`
- 5.2 Entities / External Sources: the embedded validation Word of the template is removed (section left empty).
- 6 Change log: only `1.0 | dd / mm / yyyy (today) | Document creation`.
- Index: entries pointing to sections the template does not have are removed and the index is regenerated with Word (`--no-word` skips it; then press F9 on the index in Word).
- Everything else (3.3 data load strategy and schedule tables, service level, knowledge base...) stays as in the template.

Output: `out\<view lowercase> <YYYYMMDD>.docx` (`--output-dir` at extract, or `--output` at build). Always hand it to the user. The data model Excel it cites is the one the `cap-dm-lineage-excel` skill writes with the same name in `out\`.

Pending (the user will provide them): the plans' schedule dictionary to fill the PRO time of 3.3.2, and a validation Word with screenshots to attach in 5.2.

## Implementation notes

The template is `assets/ENTITY_TEMPLATE.docx` (copy of `src/site_nmt 20260309.docx`); `--template` overrides it. The script edits `word/document.xml` and the footer as text (no lxml): a replaced paragraph keeps its `pPr` and the first run's format, table rows are cloned from the template's first data row. Paragraphs are located by their template text (`... model`, `This document describes the`, `This entity contains`, `.xlsx`, `contains the fields used in this model.`) and tables by their header (`Logic / Filter`, `KPIs/Fields`, `RLS Role`, `Field`+`Masking Policy`, `Ver.`); if the template changes, keep those texts. To check the result, export it to PDF with Word COM (`ExportAsFixedFormat(path, 17)`) and render pages with `pdftoppm -png`.
