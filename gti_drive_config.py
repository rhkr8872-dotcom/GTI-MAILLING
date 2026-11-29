"""Fetch private configuration XLSX bytes without publishing them in git."""
import hashlib
import io
from pathlib import Path
import os
from gti_drive_upload import XLSX

CONFIG = {
    'sites.xlsx': '1tNAds7qZrHx_5Mv7am5krI8ZdHd5ZUmc',
    'keyword.xlsx': '1TW6i7X5Y5WTz7OcTUwnZLguvwisDUQmX',
    'gti_master.xlsx': '1WCKoQVPhx2itbMLM1V9dIyLJRCBImkUz',
}


def fetch_configs(base, service):
    import pandas as pd
    for name, fid in CONFIG.items():
        meta = service.files().get(fileId=fid, fields='id,mimeType,md5Checksum,size,parents').execute()
        if meta.get('mimeType') != XLSX or os.environ['GTI_DRIVE_FOLDER_ID'] not in meta.get('parents', []):
            raise RuntimeError('INVALID_DRIVE_CONFIG: ' + name)
        data = service.files().get_media(fileId=fid).execute()
        if len(data) != int(meta['size']) or hashlib.md5(data).hexdigest() != meta['md5Checksum']:
            raise RuntimeError('CONFIG_CHECKSUM_FAILED: ' + name)
        sheet = 'SITE_RSS' if name == 'gti_master.xlsx' else 0
        frame = pd.read_excel(io.BytesIO(data), sheet_name=sheet)
        expected = {'keyword'} if name == 'keyword.xlsx' else {'site_name', 'url', 'active'}
        if not expected.issubset(frame.columns):
            raise RuntimeError('CONFIG_SCHEMA_FAILED: ' + name)
        target = Path(base) / name
        target.parent.mkdir(parents=True, exist_ok=True)
        temporary = target.with_suffix('.download')
        temporary.write_bytes(data)
        temporary.replace(target)
        print('CONFIG_VERIFIED:', name, 'rows=', len(frame))
