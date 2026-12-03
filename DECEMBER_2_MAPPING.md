# December 2 Cooperstown export

The default input for `upload_cooperstown.py` and `Run-CooperstownUpload.ps1` is now
`C:\Users\LukeKryka\Downloads\Coopertown Ajera Data_12.2.26.xlsx`.

The existing Brightfields `.env` is reused only for `PNP_CLIENT_ID` on an explicit
upload. All three destinations remain on Test34: ClientDatabase Test,
ProjectDatabase Test, and TaskDatabase Test. No upload was performed during setup.

## New fields

| Source | Upload mapping |
| --- | --- |
| Phase Key | AjeraTaskKey, numeric; duplicate keys block every occurrence |
| Phase Manager | TaskManager, text; a blank stays blank |
| Billing Manager | BillingManager, text |
| Client CM | Project ClientManager, matched by Client Key, when project CM is absent |
| PIC / PIC Key | Preserved in original source metadata; no matching upload field assumed |
| CM Key / PM Key / Phase Manager Key / BM Key | Preserved as Ajera metadata; never used as SharePoint people IDs |
| Project Type | TaskType1, using the exported description |
| Project Type Key | Preserved in metadata; no taxonomy mapping assumed |

Existing project/client/status/address mappings and Test34 relationship resolution
are retained. The previous export is still accepted with `-Workbook`; phase
manager falls back to project manager only when the Phase Manager column is absent.
The full source values and mapped internal-field payloads are in each preview's
`upload_plan.json`. The source Excel file is never modified.

## Offline result

| Kind | Total | Eligible | Blocked |
| --- | ---: | ---: | ---: |
| Clients | 53 | 53 | 0 |
| Projects | 88 | 88 | 0 |
| Phases | 95 | 92 | 3 |

Remaining source issues are all on **CT Ajera Phases**:

- Row 60: M038.001.001 / Phase Key 93075 duplicates row 61.
- Row 61: M038.001.001 / Phase Key 93075 duplicates row 60, and Project Key 93076 identifies M038.002.
- Row 62: M038.001.002 also points to Project Key 93076 / M038.002.

Confirm the correct phase IDs AND Phase Key for row 61. Renaming the phase ID
alone will not resolve its duplicate Phase Key. No values have been auto-corrected.

## Commands

Offline preview (default):

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1"
```

Future upload after correcting the source:

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1" -Apply
```

To deliberately upload only eligible rows in the future, add `-SkipBlocked`.
Existing matching items are skipped rather than updated. If older testing items
have different identifiers or missing Ajera phase keys, the identity/relationship
checks may stop the upload for review; no existing records are overwritten.

Run offline checks with `python -m unittest discover -s tests -v`. Tests cover
both the original and updated export, with mocked PnP commands and no sign-in.
