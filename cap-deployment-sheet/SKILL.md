---
name: cap-deployment-sheet
description: Fills the Cellnex/SDG CAP deployment sheet (Word, "Development sheet" / WORD-SUBIDA) from a release tag worksheet and its Jira issue (CDM-XXXXX in EXTERNAL_SOURCES.JIRA_PRO.ODS_ISSUES), with the deployment, validation and rollback scripts saved as .sql files and attached to the Word. Use when the user asks for the deployment sheet, "documento de subida", "word de despliegue" or to document a tag for a release.
---

# CAP deployment sheet

Run from the project root (it connects with your own Snowflake user from `config/snw_user.json`, SSO through the browser). Snowflake access is **read-only**: the Jira issue and `INFORMATION_SCHEMA` of the target database. Needs Microsoft Word installed (the scripts are embedded through Word COM).

```powershell
python "<this skill dir>\build_deployment_sheet.py" --tag-file out/<SOURCE>/TAG_<NAME>.sql [--tag cdm-XXXXX_vN] [--jira-key CDM-XXXXX] [--database CAP_QUA] [--author "Nicolas Gorostidi"] [--output file.docx]
```

- `--tag-file`: worksheet produced by the `snowflake-release-tag` skill.
- `--tag`: the CICD tag name with its version (`cdm-9179_v8`, `CDM-9179_V3` when it is recreated). It goes as is to TAG CICD and to the rollback `QUERY_TAG`, without editing the script. Default: the script's `QUERY_TAG` (or the Jira key).
- The Jira key is the number right after `cdm` in the tag name (`--tag`, else `QUERY_TAG`), without version suffixes (`cdm-9179_v8`, `CDM-9179_1` → `CDM-9179`). Pass `--jira-key` when the tag is not named after the Jira task, or has no `cdm-` key.
- Jira is read with `USE SECONDARY ROLES ALL` (reading it needs `G_SNW_EXT_JIRA_READER`, which may be a secondary role).
- The template is `assets/WORD-SUBIDA.docx` (header, footer, logos, embedded fonts); `--template` overrides it.

## Outputs (next to the tag file)

- `DEPLOYMENT_SHEET_<KEY>.docx`
- `DEPLOYMENT_<KEY>.sql` (only the statements between `ALTER SESSION SET QUERY_TAG` and `ALTER SESSION UNSET QUERY_TAG`, without those two lines), `VALIDATION_<KEY>.sql`, `ROLLBACK_<KEY>.sql`

## Validation script

- Taken from the tag: from the comment line that starts with `-- Validacion` (any case, `-- Validación`, `-- Validation`) to the end, looked for after the query-tag block.
- When the script has none (hand-written tags, plain deployment scripts), it is **generated from the deployment** (read-only, qualified with `--database`):
  - CICD query history of the tag;
  - existence of every created table / view in `INFORMATION_SCHEMA.TABLES`;
  - one `CAP_TECH_ETL_JOB_MASTER` row per inserted job;
  - the values of the jobs the tag updates (by their new `DS_JOB_NAME` when it is renamed);
  - for the `CAP_DM` views, the same key checks as `snowflake-release-tag`; for the other views, a row count.

  A `[WARN]` line says so: tell the user to review it.
- No script is ever written empty, and the run fails if the Word file does not end with the 3 attachments.

## Fields filled

| Field | Value |
|---|---|
| DEPLOYMENT NAME | Jira `summary` (`DS_FIELDNAME = 'ISSUES.FIELDS.summary'`) |
| DEPLOYMENT ID | Jira key |
| RESPONSIBLE / AUTHOR | `--author` (default Nicolas Gorostidi) |
| DEPLOYMENT DATE | today, dd/mm/yyyy |
| SHORT DESCRIPTION | Jira `description` (`ISSUES.FIELDS.description`) |
| AFFECTED TABLES LIST | bullets with the `CAP_DM` tables created by the tag (tables only, no views) |
| DICCIONARIOS DD03L | only if the tag references DD03L or a dictionary table; otherwise blank |
| DEPLOYMENT SQL SCRIPT | attached `DEPLOYMENT_<KEY>.sql` |
| DEPLOYMENT VALIDATION SCRIPT | attached `VALIDATION_<KEY>.sql` |
| ROLLBACK SCRIPT | attached `ROLLBACK_<KEY>.sql` |
| TAG CICD | `--tag`, else the script's `QUERY_TAG`: full tag name, with version |

Every other field and the acceptance-testing checklists stay blank. The first table is resized to the text width (8494 dxa, like the other tables); added text uses the template font (Calibri 9 pt), left aligned.

## Rollback logic

Checks which tag objects already exist in the target database:
- objects created by the tag: `DROP VIEW IF EXISTS` of the DM views (RELEASE_MANAGER), then of the DWH PIT / PIT LINK views and `DROP TABLE IF EXISTS` in order DM → DWH → HIST → ODS (CDH_DEVELOPER);
- objects that already existed: not dropped; the script adds commented Time Travel `CLONE ... BEFORE(STATEMENT => ...)` lines to restore them;
- `DELETE` of the tag's `CAP_TECH_ETL_JOB_MASTER` rows by `ID_PROJECT`, `DS_SOURCE` and `DS_JOB_NAME`.

It runs under its own `QUERY_TAG = '<tag>_ROLLBACK'`. Report to the user how many objects already existed, since that changes the rollback.

The change-request Excel of the same tag is filled by the `cap-deployment-excel` skill.

## Checking the result

Open it with Word COM and export to PDF to look at it (LibreOffice's wrapper does not work on this Windows machine; `pdftoppm` only works with `-png`). Expect `InlineShapes.Count = 3` (the attachments).
