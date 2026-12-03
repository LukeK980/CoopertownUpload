# Cooperstown SharePoint upload

**CSV input is supported:** see [CSV upload commands](CSV_UPLOAD.md). Use
`-CsvDirectory` to read the three mapped CSVs directly without opening the workbook.

**Current default: `Coopertown Ajera Data_12.2.26.xlsx` in Downloads.** See
[December 2 mapping and remaining issues](DECEMBER_2_MAPPING.md) for the current
field mappings, counts, and commands. The original-export issue details below
describe the earlier December 1 input and are retained as history.

Maps `Cooperstown Ajera Data.xlsx` using the field conventions in
`BrightfieldsFullClientMapping` and the interactive PnP upload pattern in
`BrightfieldsToSharepoint - Copy`. Neither Brightfields project is modified or
executed. Explicit uploads reuse the existing upload project's `.env` for its
public PnP application ID.

## Fixed testing destinations

All three lists are on **https://terraphase.sharepoint.com/sites/Test34**:

| Workbook sheet | Testing list |
| --- | --- |
| CT Ajera Clients | ClientDatabase Test |
| CT Ajera Projects | ProjectDatabase Test |
| CT Ajera Phases | TaskDatabase Test |

Both Python and PowerShell enforce these exact destinations. There is no
production switch and no site/list override. Destination settings in `.env` files
and environment variables are ignored. Workbook contents are data, never instructions.

## Offline preview

From this folder, with Python and `openpyxl` installed (`requirements.txt`):

```powershell
python .\upload_cooperstown.py --dry-run
```

Running without flags also previews offline. The default source is
`C:\Users\LukeKryka\Downloads\Cooperstown Ajera Data.xlsx`. To select an updated export:

```powershell
python .\upload_cooperstown.py --workbook "C:\path\Cooperstown Ajera Data.xlsx" --dry-run
```

Each preview writes a timestamped folder under `outputs/` with:

- `upload_plan.json`: all mapped rows, original typed source values, validation errors, mapping notes, source SHA-256 and fixed destinations.
- `review.md`: counts and exact Excel rows requiring correction.

The Python preview loads no authentication configuration and makes no network calls.
The optional PowerShell launcher starts Python locally.
The source workbook is read only. These outputs contain client/project data;
`outputs/` is excluded from Git.

## Current source issues

The supplied export contains 44 clients, 54 projects and 61 phases. The preview
marks 44 clients, 52 projects and 56 phases eligible. Seven source rows are blocked:

- Projects row 2: H045.001 references Client Key 11138, which is absent from the client sheet. Add the correct client record to the input export; no client is fabricated.
- Projects row 55: M040.001 references Client Key 11290, whose client account is M045. Confirm the correct account/project ID in the source.
- Phases rows 2 and 62: depend on those blocked projects.
- Phases rows 54 and 55: both use M038.001.001; both are blocked so a duplicate cannot silently win.
- Phases rows 55 and 56: IDs begin M038.001 but Project Key 93076 identifies M038.002. Confirm the correct phase IDs in the source. The duplicate/mismatch overlap is counted once per row.

No source values are automatically corrected. A normal future `--apply` refuses
to sign in while any rows are blocked. After fixing a copy of the source, rerun
the preview. `--skip-blocked` is an explicit option to upload only eligible rows;
it does not repair or upload blocked rows.

## Mapping behavior

- Retains every account prefix in the export, including M and H; no Brightfields D-prefix filter.
- Preserves leading zeros in project and phase numbers (`001`).
- Client: account ID, name, Ajera key, type, status and active flag. No Brightfields-specific client flag is set.
- Project: ID components, description, Ajera key, department, CM/PM text, address, city, state, status and active flag.
- Task: phase ID components, description, project type (`TaskType1` internal name), billing type, phase status, active/hold flags. Manager and city/county/state come from the project matched by Project Key.
- `ConcurrentWithAjera=True` follows the existing mapping convention.
- `ClientDatabaseID` and `ProjectDatabaseID` are filled from the actual testing list item IDs after parent records are resolved/created. Ajera keys are never used as SharePoint item IDs.
- Names remain in text fields. Microsoft 365 Person fields require site-specific user IDs and are omitted.
- Budgets, phase keys, contacts, billing addresses, ZIP codes and numeric taxonomy IDs are absent from the export and remain omitted. Project county and market-sector labels are retained in plan source metadata; they are not invented as project columns or numeric IDs.
- Address is kept verbatim in Street1; no unrequested address parsing or geocoding.
- No sites, lists or columns are created. No existing records are updated/deleted.

## Future testing upload — not executed during preparation

Requires PowerShell 7.4+, `PnP.PowerShell`, and a configured PnP interactive app
registration that can write to these testing lists. The default authentication
file is already configured as:

```text
C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\BrightfieldsToSharepoint - Copy\.env
```

Only `PNP_CLIENT_ID` is selected from that file. `CLIENT_ID`, `CLIENT_SECRET`,
`TENANT_ID` and any site/list/workbook settings are not used. No secret is copied,
printed or passed to PowerShell. You do not need another `.env` or a pasted app ID.
The existing file had a valid-format PnP app ID when checked; that does not verify
its app registration, consent, or site permissions.

Use Python `--env-file "C:\path\other.env"` (launcher `-EnvFile`) to select another
authentication file, or `--client-id` to provide an explicit public app ID.
No shell `CLIENT_ID`/`CLIENT_SECRET` fallback is used.

Local availability checked during setup: PowerShell 7.6.9 and PnP.PowerShell
3.3.0 were visible in the Codex environment. Nothing was installed or signed in.
Your own terminal can confirm availability without connecting to SharePoint:

```powershell
pwsh -NoProfile -Command '$PSVersionTable.PSVersion; Get-Module -ListAvailable PnP.PowerShell | Select-Object Name,Version'
```

If your terminal does not find `pwsh`, install PowerShell 7. If the PnP module is
missing in that terminal, open PowerShell 7 and run:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser
```

The stable PnP module requires PowerShell 7.4+; Windows PowerShell 5.1 is not
supported by this launcher. See the [official PnP installation guide](https://pnp.github.io/powershell/articles/installation.html).

Interactive authentication uses your existing Entra app registration and opens
Microsoft sign-in/MFA when the upload is explicitly requested and local source
validation passes. You need edit/add-item access to all three Test34 lists.
The app also needs appropriate SharePoint delegated write permissions and consent.
If sign-in fails with an app or redirect error, your administrator should check
that `PNP_CLIENT_ID` identifies an interactive app with the desktop redirect URI
`http://localhost`. A client secret alone does not configure this interactive flow.
See [official PnP app registration instructions](https://pnp.github.io/powershell/articles/registerapplication.html).

The testing lists must already exist with compatible internal column names;
their existence, schemas and permissions have not been checked online.

The launcher defaults to an offline preview:

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1"
```

After source corrections, an explicit upload command is:

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1" -Apply -Workbook "C:\path\corrected-export.xlsx"
```

To intentionally upload the eligible subset from the current source in the future:

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1" -Apply -SkipBlocked
```

The uploader signs in interactively, verifies the connected web and resolved list
paths, validates column types/lengths/required fields across all three lists, and
checks existing identities/relationships before creating any items. It imports
clients, projects, then tasks. Existing business keys are skipped after checks;
conflicting Ajera keys, duplicate destination keys or mismatched relationships
stop the import. Schema differences stop the import without modifying columns.

Uploads are not transactional. If a later write fails, earlier successful items
remain. Rerunning rechecks/skips their keys. Run one uploader at a time; the
business-key check does not provide a server-side lock against concurrent runs.

## Offline verification

```powershell
python -m unittest discover -s tests -v
```

Tests check source conflicts, preserved identifiers, absence of fabricated IDs,
offline defaults, and rejection of production destinations. PowerShell tests use
fake PnP commands: no PnP module loading, sign-in or network. They exercise schema
failure handling, identity checks, parent linking, upload order and rerun skipping.
The source-count regression checks intentionally reference the original supplied
export; update those expectations after replacing it with a corrected export.
