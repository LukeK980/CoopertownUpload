"""Map the Cooperstown export; preview offline unless --apply is explicit.

Testing destinations are deliberately fixed. No Ajera connection is made.
Workbook cell contents are data, never commands or configuration.
"""
from __future__ import annotations

import argparse
import csv
from collections import Counter
from datetime import datetime, timezone
import hashlib
import json
import math
from pathlib import Path
import re
import shutil
import subprocess
import sys

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = Path.home() / 'Downloads' / 'Coopertown Ajera Data_12.2.26.xlsx'
DEFAULT_ENV_FILE = ROOT.parent / 'BrightfieldsToSharepoint - Copy' / '.env'
SITE = 'https://terraphase.sharepoint.com/sites/Test34'
LISTS = {'client': 'ClientDatabase Test',
         'project': 'ProjectDatabase Test',
         'task': 'TaskDatabase Test'}
KEYS = {'client': ['ClientNumber'], 'project': ['ClientNumber', 'ProjectNumber'],
        'task': ['ClientNumber', 'ProjectNumber', 'TaskPhaseNumber']}
HEADERS = {
    'CT Ajera Clients': ['Client Key', 'Status', 'Client Account ID', 'Client Name', 'Client Type'],
    'CT Ajera Projects': ['Client Key', 'Project Key', 'Status', 'Client', 'Project Description',
                         'Project ID', 'Department', 'Project Manager', 'Project Address',
                         'State', 'County', 'City', 'Market Sector Category', 'Market Sector Subcategory'],
    'CT Ajera Phases': ['Client Key', 'Project Key', 'Client', 'Project Description', 'ID',
                       'Phase Description', 'Project Status', 'Phase Status', 'Department',
                       'Project Type', 'Billing Type'],
}


def text(value):
    return '' if value is None else str(value).strip()


def integer(value):
    if isinstance(value, bool) or value is None:
        raise ValueError('Missing/invalid Ajera key')
    number = float(value)
    if not math.isfinite(number) or not number.is_integer() or number <= 0:
        raise ValueError(f'Invalid Ajera key: {value!r}')
    return int(number)


def split_id(value, count):
    value = text(value)
    pattern = r'[A-Za-z]*\d+' + r'\.\d+' * (count - 1)
    if not re.fullmatch(pattern, value):
        raise ValueError(f'Expected {count} dot-separated identifier components: {value!r}')
    parts = value.split('.')
    return [parts[0], *[normalize_sequence_number(part) for part in parts[1:]]]


def normalize_sequence_number(value):
    """Project and task numbers are exactly three digits; never truncate."""
    value = text(value)
    if not re.fullmatch(r'\d{1,3}', value):
        raise ValueError(f'Project/task number must contain 1 to 3 digits: {value!r}')
    return value.zfill(3)


def status_fields(value, active_field):
    value = text(value)
    known = {'Active', 'Preliminary', 'WorkHold', 'Hold', 'Inactive', 'Closed', 'Complete'}
    if value not in known:
        raise ValueError(f'Unrecognized status: {value!r}')
    return {'Status': value, active_field: value in {'Active', 'Preliminary'}}


def read_source(path):
    """Read cached, typed cell values; reject formulas rather than trust stale caches."""
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        result = {}
        for sheet, required in HEADERS.items():
            if sheet not in workbook.sheetnames:
                raise ValueError(f'Missing worksheet: {sheet}')
            iterator = workbook[sheet].iter_rows()
            headers = [text(c.value) for c in next(iterator)]
            if len(set(headers)) != len(headers) or any(h not in headers for h in required):
                raise ValueError(f'{sheet}: missing/duplicate headers; expected {required}')
            rows = []
            for cells in iterator:
                if all(c.value is None for c in cells):
                    continue
                if any(c.data_type in {'f', 'e'} for c in cells):
                    raise ValueError(f'{sheet} row {cells[0].row}: formulas/errors require a values-only export')
                rows.append({'sheet': sheet, 'row': cells[0].row,
                             'values': dict(zip(headers, [c.value for c in cells]))})
            result[sheet] = rows
        return result
    finally:
        workbook.close()


def business_key(fields, kind):
    return tuple(text(fields.get(k)).casefold() for k in KEYS[kind])


def validate_fields(record):
    for name, value in record['fields'].items():
        if isinstance(value, str):
            maximum = 12 if name in {'ClientNumber', 'ProjectNumber', 'TaskPhaseNumber'} else 255
            if name == 'JobLocation_State':
                maximum = 2
            if len(value) > maximum:
                record['errors'].append(f'{name} exceeds {maximum} characters; value retained')


def build_plan(path):
    path = Path(path).resolve()
    source = read_source(path)
    groups = {kind: [] for kind in LISTS}

    def record(kind, row):
        item = {'source': row, 'fields': {}, 'errors': [], 'warnings': []}
        groups[kind].append(item)
        return item, row['values']

    for row in source['CT Ajera Clients']:
        item, r = record('client', row)
        try:
            number = text(r['Client Account ID'])
            if not re.fullmatch(r'[A-Za-z]*\d+', number):
                raise ValueError('Invalid Client Account ID')
            item['fields'] = {'Title': text(r['Client Name']), 'ClientNumber': number,
                              'ClientName': text(r['Client Name']), 'AjeraClientKey': integer(r['Client Key']),
                              'ClientType': text(r['Client Type']), 'ConcurrentWithAjera': True,
                              **status_fields(r['Status'], 'ActiveClient')}
            if not item['fields']['ClientName']:
                raise ValueError('Client Name is blank')
        except (ValueError, TypeError) as exc:
            item['errors'].append(str(exc))

    # Duplicate identities are ambiguous: retain and block every occurrence.
    def block_duplicates(kind, fields):
        for field in fields:
            counts = Counter(text(i['fields'].get(field)).casefold() for i in groups[kind])
            for i in groups[kind]:
                value = text(i['fields'].get(field)).casefold()
                if value and counts[value] > 1:
                    i['errors'].append(f'Duplicate {field}: {value}')

    block_duplicates('client', ['ClientNumber', 'AjeraClientKey'])
    clients = {i['fields'].get('AjeraClientKey'): i for i in groups['client'] if not i['errors']}
    for row in source['CT Ajera Projects']:
        item, r = record('project', row)
        try:
            client_number, project_number = split_id(r['Project ID'], 2)
            item['fields'] = {
                'Title': text(r['Project Description']), 'ProjectName': text(r['Project Description']),
                'ClientNumber': client_number, 'ProjectNumber': project_number,
                'AjeraProjectKey': integer(r['Project Key']),
                'BillingDepartment': text(r['Department']), 'ClientManager': text(r.get('CM')),
                'ProjectManager': text(r['Project Manager']),
                'JobLocation_Street1': text(r['Project Address']),
                'JobLocation_State': text(r['State']), 'JobLocation_City': text(r['City']),
                'ConcurrentWithAjera': True, **status_fields(r['Status'], 'ActiveProject'),
            }
            client = clients.get(integer(r['Client Key']))
            if client and not item['fields']['ClientManager']:
                item['fields']['ClientManager'] = text(client['source']['values'].get('CM'))
            if not client:
                item['errors'].append('Client Key is missing or ambiguous in CT Ajera Clients')
            elif client['fields']['ClientNumber'].casefold() != client_number.casefold():
                item['errors'].append(f"Project ID client {client_number} disagrees with client account {client['fields']['ClientNumber']}")
            if not item['fields']['ProjectName']:
                item['errors'].append('Project Description is blank')
            item['warnings'].append('County and market-sector labels retained in source metadata; no numeric taxonomy ID inferred')
        except (ValueError, TypeError) as exc:
            item['errors'].append(str(exc))
    block_duplicates('project', ['AjeraProjectKey'])

    def block_keys(kind):
        counts = Counter(business_key(i['fields'], kind) for i in groups[kind])
        for item in groups[kind]:
            key = business_key(item['fields'], kind)
            if all(key) and counts[key] > 1:
                item['errors'].append(f'Duplicate {kind} business key: {".".join(key)}')

    block_keys('project')
    projects = {i['fields'].get('AjeraProjectKey'): i for i in groups['project'] if not i['errors']}
    for row in source['CT Ajera Phases']:
        item, r = record('task', row)
        try:
            client_number, project_number, task_number = split_id(r['ID'], 3)
            item['fields'] = {
                'Title': text(r['Phase Description']), 'TaskName': text(r['Phase Description']),
                'ClientNumber': client_number, 'ProjectNumber': project_number, 'TaskPhaseNumber': task_number,
                'TaskType1': text(r['Project Type']), 'TaskBillingType': text(r['Billing Type']),
                **status_fields(r['Phase Status'], 'TaskPhaseActive'),
                'WorkHold': text(r['Phase Status']) in {'WorkHold', 'Hold'}, 'ConcurrentWithAjera': True,
            }
            if text(r.get('Phase Key')):
                item['fields']['AjeraTaskKey'] = integer(r['Phase Key'])
            item['fields']['BillingManager'] = text(r.get('Billing Manager'))
            item['fields']['TaskManager'] = text(r.get('Phase Manager'))
            parent = projects.get(integer(r['Project Key']))
            if not parent:
                item['errors'].append('Parent Project Key is missing, blocked, or ambiguous')
            else:
                p = parent['fields']
                if (client_number.casefold(), project_number.casefold()) != business_key(p, 'project'):
                    item['errors'].append(f"Phase ID does not match parent project {p['ClientNumber']}.{p['ProjectNumber']}")
                if integer(r['Client Key']) != integer(parent['source']['values']['Client Key']):
                    item['errors'].append('Phase Client Key does not match parent project Client Key')
                item['fields'].update({'Task_City': p['JobLocation_City'],
                                       'Task_State': p['JobLocation_State'],
                                       'Task_County': text(parent['source']['values']['County'])})
                if 'Phase Manager' not in r:
                    item['fields']['TaskManager'] = p.get('ProjectManager', '')
                    item['warnings'].append('Phase Manager column absent; task manager inherited from parent project')
                item['warnings'].append('Task location inherited from parent project by Project Key')
            if not item['fields']['TaskName']:
                item['errors'].append('Phase Description is blank')
        except (ValueError, TypeError) as exc:
            item['errors'].append(str(exc))
    block_keys('task')
    block_duplicates('task', ['AjeraTaskKey'])
    for kind, rows in groups.items():
        for item in rows:
            validate_fields(item)
            if not all(business_key(item['fields'], kind)):
                item['errors'].append('Incomplete business key')
            # Do not send empty optional values or fabricate absent budgets, people IDs, or phase keys.
            item['fields'] = {k: v for k, v in item['fields'].items() if v is not None and v != ''}

    # Late validation failures on a parent must also block its children.
    valid_clients = {i['fields'].get('ClientNumber', '').casefold() for i in groups['client'] if not i['errors']}
    for item in groups['project']:
        if text(item['fields'].get('ClientNumber')).casefold() not in valid_clients:
            item['errors'].append('Client is not eligible for upload')
    valid_projects = {business_key(i['fields'], 'project') for i in groups['project'] if not i['errors']}
    for item in groups['task']:
        if business_key(item['fields'], 'task')[:2] not in valid_projects:
            item['errors'].append('Parent project is not eligible for upload')

    return {'version': 1, 'siteUrl': SITE, 'lists': dict(LISTS),
            'sourceWorkbook': str(path), 'sourceSha256': hashlib.sha256(path.read_bytes()).hexdigest(),
            'createdUtc': datetime.now(timezone.utc).isoformat(), 'groups': groups,
            'summary': {kind: {'total': len(rows), 'eligible': sum(not i['errors'] for i in rows),
                               'blocked': sum(bool(i['errors']) for i in rows)} for kind, rows in groups.items()},
            'mappingNotes': [
                'Based on BrightfieldsFullClientMapping mappings and BrightfieldsToSharepoint - Copy internal field names/PnP upload pattern.',
                'No D-prefix filter: retain every client, project and phase in this export.',
                'ClientDatabaseID and ProjectDatabaseID are resolved from Test34 list item IDs at upload time, never Ajera keys.',
                'Person fields are omitted: source names are text, not site-specific SharePoint user IDs.',
                'Phase Key maps to AjeraTaskKey when supplied. Phase Manager and Billing Manager map to text fields; absent optional values are omitted.',
                'Project ClientManager uses project CM when supplied, otherwise the linked client CM. PIC and employee keys remain source metadata, not SharePoint user IDs.',
                'Budgets, contact/billing details, ZIP codes and numeric market-sector IDs are omitted when not supplied.',
                'Project Address is retained verbatim in Street1; City and State use their separate source columns.',
                'All original source columns, including unmapped values, remain under each row source.values.',
                'Existing business keys are skipped after identity checks; no updates, deletes, sites, lists or columns are created.',
            ]}


def validate_destinations(plan):
    if plan.get('siteUrl') != SITE or plan.get('lists') != LISTS:
        raise ValueError('Only the fixed Test34 site and three approved testing lists are allowed')


def export_mapping_csvs(plan, folder):
    """Export every mapped row for review, including blocked rows and source references.

    Relationship IDs are resolved by the uploader, so remain absent here.
    These CSVs can be used as input with --csv-dir.
    """
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    for kind, rows in plan['groups'].items():
        fields = list(dict.fromkeys(name for row in rows for name in row['fields']))
        relationships = ['ClientDatabaseID'] if kind == 'project' else ['ClientDatabaseID', 'ProjectDatabaseID'] if kind == 'task' else []
        fields += [name for name in relationships if name not in fields]
        metadata = ['UploadStatus', 'ValidationErrors', 'SourceSheet', 'SourceExcelRow']
        destination = folder / f'{LISTS[kind].replace(" ", "_")}_Mapped.csv'
        with destination.open('w', encoding='utf-8-sig', newline='') as handle:
            writer = csv.DictWriter(handle, fieldnames=metadata + fields)
            writer.writeheader()
            for row in rows:
                writer.writerow({
                    'UploadStatus': 'Blocked' if row['errors'] else 'Eligible',
                    'ValidationErrors': '; '.join(row['errors']),
                    'SourceSheet': row['source']['sheet'],
                    'SourceExcelRow': row['source']['row'],
                    **row['fields'],
                })


def build_csv_plan(folder):
    """Read the three mapped CSVs directly, preserving text business identifiers."""
    folder = Path(folder).resolve()
    common = {'Title', 'ClientNumber', 'Status', 'ConcurrentWithAjera'}
    allowed = {
        'client': common | {'ClientName', 'AjeraClientKey', 'ClientType', 'ActiveClient'},
        'project': common | {'ClientDatabaseID', 'ProjectName', 'ProjectNumber', 'AjeraProjectKey', 'BillingDepartment',
                            'ClientManager', 'ProjectManager', 'JobLocation_Street1', 'JobLocation_State',
                            'JobLocation_City', 'ActiveProject'},
        'task': common | {'ClientDatabaseID', 'ProjectDatabaseID', 'TaskName', 'ProjectNumber', 'TaskPhaseNumber', 'AjeraTaskKey',
                         'BillingManager', 'TaskManager', 'TaskType1', 'TaskBillingType', 'TaskPhaseActive',
                         'WorkHold', 'Task_City', 'Task_State', 'Task_County'},
    }
    boolean_fields = {'ConcurrentWithAjera', 'ActiveClient', 'ActiveProject', 'TaskPhaseActive', 'WorkHold'}
    number_fields = {'AjeraClientKey', 'AjeraProjectKey', 'AjeraTaskKey'}
    metadata = {'UploadStatus', 'ValidationErrors', 'SourceSheet', 'SourceExcelRow'}
    groups, sources = {}, {}
    for kind in LISTS:
        path = folder / f'{LISTS[kind].replace(" ", "_")}_Mapped.csv'
        sources[kind] = {'path': str(path), 'sha256': hashlib.sha256(path.read_bytes()).hexdigest()}
        groups[kind] = []
        with path.open(encoding='utf-8-sig', newline='') as handle:
            reader = csv.DictReader(handle)
            headers = reader.fieldnames or []
            required = set(KEYS[kind]) | ({'AjeraClientKey', 'ClientName'} if kind == 'client' else
                                        {'AjeraProjectKey', 'ProjectName'} if kind == 'project' else {'TaskName'})
            if len(headers) != len(set(headers)) or required - set(headers) or set(headers) - allowed[kind] - metadata:
                raise ValueError(f'{path.name}: missing, duplicate or unsupported columns. Required: {sorted(required)}')
            for row_number, row in enumerate(reader, 2):
                if None in row or any(v is None for v in row.values()):
                    raise ValueError(f'{path.name} CSV row {row_number}: wrong column count')
                errors, fields = [], {}
                status = text(row.get('UploadStatus'))
                prior_error = text(row.get('ValidationErrors'))
                if prior_error:
                    errors.append(prior_error)
                if status and status not in {'Eligible', 'Blocked'}:
                    errors.append('UploadStatus must be Eligible or Blocked')
                if status == 'Blocked' and not prior_error:
                    errors.append('Row marked Blocked; review and explicitly clear the status after correction')
                for name in (h for h in headers if h not in metadata):
                    value = text(row[name])
                    if name in {'ClientDatabaseID', 'ProjectDatabaseID'}:
                        if value:
                            errors.append(f'{name} must be blank; IDs are resolved from Test34 during upload')
                        continue
                    if not value:
                        continue
                    try:
                        if name in boolean_fields:
                            if value.casefold() not in {'true', 'false', '1', '0'}:
                                raise ValueError(f'{name}: expected True/False or 1/0')
                            fields[name] = value.casefold() in {'true', '1'}
                        elif name in number_fields:
                            fields[name] = integer(value)
                        elif name in {'ProjectNumber', 'TaskPhaseNumber'}:
                            fields[name] = normalize_sequence_number(value)
                        else:
                            fields[name] = value
                    except (ValueError, TypeError) as exc:
                        errors.append(str(exc))
                for name in required:
                    if name not in fields:
                        errors.append(f'Missing required value: {name}')
                identifier = '.'.join(text(fields.get(name)) for name in KEYS[kind])
                try:
                    split_id(identifier, len(KEYS[kind]))
                except ValueError as exc:
                    errors.append(str(exc))
                item = {'source': {'sheet': path.name, 'row': row_number, 'values': row},
                        'fields': fields, 'errors': errors, 'warnings': []}
                validate_fields(item)
                groups[kind].append(item)
    # Validate all identities, including blocked records, so no duplicate silently wins.
    for kind, rows in groups.items():
        identity = {'client': 'AjeraClientKey', 'project': 'AjeraProjectKey', 'task': 'AjeraTaskKey'}[kind]
        keys = Counter(business_key(i['fields'], kind) for i in rows)
        ids = Counter(i['fields'].get(identity) for i in rows if identity in i['fields'])
        for item in rows:
            if keys[business_key(item['fields'], kind)] > 1:
                item['errors'].append('Duplicate CSV business key')
            if identity in item['fields'] and ids[item['fields'][identity]] > 1:
                item['errors'].append(f'Duplicate {identity}')
    clients = {business_key(i['fields'], 'client') for i in groups['client'] if not i['errors']}
    for item in groups['project']:
        if business_key(item['fields'], 'client') not in clients:
            item['errors'].append('Missing or blocked client in CSV input')
    projects = {business_key(i['fields'], 'project') for i in groups['project'] if not i['errors']}
    for item in groups['task']:
        if business_key(item['fields'], 'project') not in projects:
            item['errors'].append('Missing or blocked parent project in CSV input')
    return {'version': 1, 'siteUrl': SITE, 'lists': dict(LISTS), 'sourceCsvs': sources,
            'createdUtc': datetime.now(timezone.utc).isoformat(), 'groups': groups,
            'summary': {kind: {'total': len(rows), 'eligible': sum(not i['errors'] for i in rows),
                               'blocked': sum(bool(i['errors']) for i in rows)} for kind, rows in groups.items()},
            'mappingNotes': ['Input is the three mapped CSVs; the Excel workbook is not read.',
                             'Source row numbers in this report refer to CSV records, including the header.',
                             'Original SourceSheet/SourceExcelRow columns are retained as metadata only.',
                             'Blocked status and validation messages are retained. After confirming a correction, clear ValidationErrors and set UploadStatus to Eligible.',
                             'Client/project relationships are resolved to Test34 item IDs at upload time.']}


def load_interactive_client_id(env_file, override=None):
    """Select only the public PnP app ID. Never import secrets or routing settings.

    Called only for explicit --apply, after source validation. Shell CLIENT_ID
    and CLIENT_SECRET are deliberately not authentication fallbacks.
    """
    client_id = text(override)
    if not client_id:
        path = Path(env_file)
        if not path.is_file():
            raise ValueError(f'Authentication .env not found: {path}. Use --env-file or --client-id.')
        for line in path.read_text(encoding='utf-8-sig').splitlines():
            stripped = line.strip()
            if not stripped or stripped.startswith('#') or '=' not in stripped:
                continue
            key, value = stripped.split('=', 1)
            if key.strip() != 'PNP_CLIENT_ID':
                continue
            value = value.strip()
            if value.startswith(('"', "'")):
                quote = value[0]
                end = value.find(quote, 1)
                if end < 0 or (value[end + 1:].strip() and not value[end + 1:].lstrip().startswith('#')):
                    raise ValueError('Malformed PNP_CLIENT_ID in authentication .env')
                value = value[1:end]
            else:
                value = re.split(r'\s+#', value, maxsplit=1)[0].strip()
            if client_id:
                raise ValueError('Duplicate PNP_CLIENT_ID in authentication .env')
            client_id = value
    if not re.fullmatch(r'[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}', client_id):
        raise ValueError('A valid PNP_CLIENT_ID application GUID is required in the selected .env or --client-id.')
    return client_id


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    source = parser.add_mutually_exclusive_group()
    source.add_argument('--workbook', type=Path)
    source.add_argument('--csv-dir', type=Path, help='Folder containing all three *_Test_Mapped.csv files; reads CSVs directly')
    parser.add_argument('--output-dir', type=Path, default=ROOT / 'outputs')
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--dry-run', action='store_true', help='Offline preview (the default)')
    mode.add_argument('--apply', action='store_true', help='Connect and create items in the fixed Test34 lists')
    parser.add_argument('--skip-blocked', action='store_true', help='Explicitly allow an eligible subset on a future --apply')
    parser.add_argument('--env-file', type=Path, default=DEFAULT_ENV_FILE,
                        help='Authentication .env; defaults to the existing BrightfieldsToSharepoint - Copy file. Only PNP_CLIENT_ID is used.')
    parser.add_argument('--client-id', help='Optional explicit PnP interactive application ID instead of the .env setting')
    args = parser.parse_args(argv)
    plan = build_csv_plan(args.csv_dir) if args.csv_dir else build_plan(args.workbook or DEFAULT_WORKBOOK)
    validate_destinations(plan)
    folder = args.output_dir / datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    folder.mkdir(parents=True, exist_ok=False)
    (folder / 'upload_plan.json').write_text(json.dumps(plan, indent=2, ensure_ascii=False, allow_nan=False), encoding='utf-8')
    export_mapping_csvs(plan, folder)
    report = ['# Cooperstown testing upload preview', '', f'Site: {SITE}', '',
              '| Kind | Testing list | Total | Eligible | Blocked |', '| --- | --- | ---: | ---: | ---: |']
    for kind, counts in plan['summary'].items():
        report.append(f"| {kind} | {LISTS[kind]} | {counts['total']} | {counts['eligible']} | {counts['blocked']} |")
    report += ['', '## Source rows requiring correction', '']
    for kind, rows in plan['groups'].items():
        for item in rows:
            if item['errors']:
                row_label = 'CSV row' if args.csv_dir else 'Excel row'
                report.append(f"- {item['source']['sheet']}, {row_label} {item['source']['row']}: {'; '.join(item['errors'])}")
    report += ['', '## Mapping notes', ''] + ['- ' + note for note in plan['mappingNotes']]
    (folder / 'review.md').write_text('\n'.join(report) + '\n', encoding='utf-8')
    print(json.dumps(plan['summary'], indent=2))
    print(f'Local preview: {folder}')
    if not args.apply:
        print('OFFLINE ONLY: no sign-in, credential loading, Ajera calls, or SharePoint calls.')
        return 0
    if any(v['blocked'] for v in plan['summary'].values()) and not args.skip_blocked:
        raise ValueError('Source rows are blocked. Correct the workbook, or explicitly use --skip-blocked for the eligible subset.')
    client_id = load_interactive_client_id(args.env_file, args.client_id)
    pwsh = shutil.which('pwsh')
    if not pwsh:
        raise ValueError('PowerShell 7.4+ and PnP.PowerShell are required for --apply')
    plan['clientId'] = client_id
    plan['skipBlocked'] = args.skip_blocked
    result = subprocess.run([pwsh, '-NoLogo', '-NoProfile', '-File', str(ROOT / 'upload_testing.ps1'), '-Apply'],
                            input=json.dumps(plan, ensure_ascii=False), text=True, encoding='utf-8')
    return result.returncode


if __name__ == '__main__':
    try:
        sys.exit(main())
    except (ValueError, OSError, KeyError) as exc:
        print(f'ERROR: {exc}', file=sys.stderr)
        sys.exit(2)
