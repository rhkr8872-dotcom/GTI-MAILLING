"""Publish an immutable current-run input pair, then a READY manifest."""
import hashlib
import io
import json
import os
import ssl
import time
from pathlib import Path
from datetime import datetime, timezone

NAMES = ('4-1.regulation_ai_summary.xlsx', '3-2.news_summary.xlsx')
XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
MARKER = 'gti_github_input_ready.json'


class ReconnectingService:
    """Retry reads and idempotent updates; never blindly replay creates."""
    def __init__(self, factory, attempts=3, sleep=time.sleep):
        self.factory, self.attempts, self.sleep = factory, attempts, sleep
        self.service = factory()

    def close(self):
        try:
            self.service.close()
        except Exception:
            pass

    def files(self):
        return self

    def __getattr__(self, method):
        def request(**kwargs):
            owner = self
            class Request:
                def execute(self):
                    for attempt in range(owner.attempts):
                        try:
                            media = kwargs.get('media_body')
                            if media is not None:
                                media.stream().seek(0)
                            return getattr(owner.service.files(), method)(**kwargs).execute()
                        except (ssl.SSLError, ConnectionError, TimeoutError, OSError):
                            # A create may have committed before the response was lost.
                            # Fail closed rather than create duplicates or publish READY.
                            if method == 'create' or attempt + 1 == owner.attempts:
                                raise
                            print('DRIVE_TRANSPORT_RETRY:', method, attempt + 1)
                            owner.close()
                            owner.sleep(2 ** attempt)
                            owner.service = owner.factory()
            return Request()
        return request


def make_service():
    return ReconnectingService(_make_service)


def _make_service():
    from google.oauth2.credentials import Credentials
    from google.auth.transport.requests import Request
    from googleapiclient.discovery import build
    info = json.loads(os.environ['GTI_DRIVE_AUTH_JSON'])
    credentials = Credentials.from_authorized_user_info(info)
    credentials.refresh(Request())
    return build('drive', 'v3', credentials=credentials, cache_discovery=False)


def validate_pair(base, started):
    import pandas as pd
    result = []
    for name in NAMES:
        path = base / name
        if not path.is_file() or path.stat().st_mtime + 1 < started:
            raise RuntimeError('MISSING_OR_STALE_INPUT: ' + name)
        frame = pd.read_excel(path)
        if not {'Headline', 'URL'}.issubset(frame.columns):
            raise RuntimeError('INVALID_INPUT_SCHEMA: ' + name)
        result.append((path, len(frame)))
    return result


def find_one(service, folder, name):
    qname = name.replace("'", "\\'")
    files, token = [], None
    while True:
        page = service.files().list(q=f"'{folder}' in parents and trashed=false and name='{qname}'",
                                    fields='files(id),nextPageToken', pageToken=token).execute()
        files.extend(page.get('files', []))
        token = page.get('nextPageToken')
        if not token:
            break
    if len(files) > 1:
        raise RuntimeError('DUPLICATE_DRIVE_FILENAME: ' + name)
    return files[0]['id'] if files else None


def put(service, folder, name, data, mime):
    from googleapiclient.http import MediaIoBaseUpload
    media = MediaIoBaseUpload(io.BytesIO(data), mimetype=mime, resumable=True)
    fid = find_one(service, folder, name)
    kwargs = dict(media_body=media, fields='id,name,size,md5Checksum,mimeType')
    if fid:
        result = service.files().update(fileId=fid, **kwargs).execute()
    else:
        result = service.files().create(body={'name': name, 'parents': [folder], 'mimeType': mime}, **kwargs).execute()
    check = service.files().get(fileId=result['id'], fields='id,name,size,md5Checksum,mimeType,parents').execute()
    if (check.get('md5Checksum') != hashlib.md5(data).hexdigest()
            or int(check.get('size', -1)) != len(data)
            or check.get('mimeType') != mime or folder not in check.get('parents', [])):
        raise RuntimeError('DRIVE_VERIFY_FAILED: ' + name)
    return check


def publish(base, started, service=None):
    from gti_report_window import report_window
    pair = validate_pair(base, started)
    start, end = report_window()
    folder = os.environ['GTI_DRIVE_FOLDER_ID']
    if not folder.isalnum() and not all(c.isalnum() or c in '_-' for c in folder):
        raise RuntimeError('INVALID_FOLDER_ID')
    if service is None:
        service = make_service()
    batch = os.environ.get('GITHUB_RUN_ID', datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ'))
    attempt = os.environ.get('GITHUB_RUN_ATTEMPT', '1')
    if not batch.isalnum() or not attempt.isdigit():
        raise RuntimeError('INVALID_RUN_ID')
    manifest = {'schema': 1, 'producer': 'github-actions', 'status': 'UPLOADING',
                'report_date': end.strftime('%Y-%m-%d'), 'run_id': batch, 'attempt': attempt,
                'window_start': start.isoformat(), 'window_end': end.isoformat(), 'files': []}
    def marker():
        put(service, folder, MARKER, json.dumps(manifest, ensure_ascii=False, indent=2).encode(), 'application/json')
    marker()  # Invalidate any previous READY before changing this batch.
    for path, rows in pair:
        name = path.stem + f'({end:%Y%m%d}-{batch}-{attempt}).xlsx'
        data = path.read_bytes()
        check = put(service, folder, name, data, XLSX)
        manifest['files'].append({'source_name': path.name, 'name': name, 'id': check['id'],
                                  'rows': rows, 'size': len(data), 'md5': check['md5Checksum']})
    manifest.update(status='READY', verified_at=datetime.now(timezone.utc).isoformat())
    marker()  # Only publish READY after both bytes have been verified.
    out = Path(os.environ.get('GITHUB_WORKSPACE', str(base))) / 'outputs'
    out.mkdir(exist_ok=True)
    (out / MARKER).write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding='utf-8')
    print('DRIVE_INPUT_PAIR_READY:', manifest['report_date'], 'files=2; no email sent')
