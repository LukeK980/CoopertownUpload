# Upload using the mapped CSV files

The uploader can now read the three mapped CSVs directly, without reading Excel.
Use `-CsvDirectory` on the launcher or `--csv-dir` with Python. All destinations
remain fixed to the three Test34 lists. The existing PnP app ID still comes from
the Brightfields `.env` only on an explicit upload.

The selected directory must contain all three exact filenames:

- ClientDatabase_Test_Mapped.csv
- ProjectDatabase_Test_Mapped.csv
- TaskDatabase_Test_Mapped.csv

## Offline preview

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1" -CsvDirectory "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\outputs\20261203_094618_716510"
```

## Future upload of eligible CSV rows

```powershell
pwsh -NoProfile -File "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\Run-CooperstownUpload.ps1" -CsvDirectory "C:\Users\LukeKryka\OneDrive - TEI\Attachments\Desktop\Coopertown Full Mapping\outputs\20261203_094618_716510" -Apply -SkipBlocked
```

Omit `-SkipBlocked` to require every row to pass first. The current CSVs have
53 eligible clients, 88 eligible projects, 92 eligible phases and 3 blocked phases.
No actual upload was performed when adding CSV support.

## Editing CSVs

Keep identifiers such as `001` as text. Excel may remove leading zeros if you
open and resave CSVs without importing identifier columns as Text. Keep the
headers and filenames unchanged. Booleans accept True/False or 1/0. Ajera keys
must be positive integers. Employee keys are never SharePoint user IDs.

ProjectNumber and TaskPhaseNumber are normalized to exactly three digits on
input and export: 1 becomes 001, and 12 becomes 012. Longer numbers and nonnumeric
values are blocked rather than truncated. Import these CSV columns as Text in
Excel to see the leading zeros.

After confirming and fixing a blocked row, clear its ValidationErrors and set
UploadStatus to Eligible. Both fields are checked; changing status alone does
not remove a validation message. Duplicate business keys and Ajera keys, missing
parents, invalid values and unsupported columns are checked again from the CSVs.
The CSVs are authoritative in this mode, so verify corrected identifiers against
Ajera: the CSVs do not contain all original relationship keys from the workbook.

UploadStatus, ValidationErrors, SourceSheet and SourceExcelRow are metadata and
are never sent to SharePoint. The generated report identifies CSV record numbers
(including the header); original Excel references remain in the metadata columns.
The project CSV includes a blank ClientDatabaseID column. The phase CSV includes
blank ClientDatabaseID and ProjectDatabaseID columns. Leave these columns blank;
the uploader resolves those IDs from Test34. Nonblank supplied IDs are blocked.
It skips existing matching records and
does not update them. Never use `-Workbook` and `-CsvDirectory` together.
