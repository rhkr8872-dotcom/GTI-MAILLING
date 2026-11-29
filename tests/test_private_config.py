import hashlib
import io
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import MagicMock, patch
import pandas as pd
from gti_drive_config import fetch_configs
from gti_drive_upload import XLSX

class ConfigTests(unittest.TestCase):
    def test_valid_config_and_checksum_guard(self):
        raw=io.BytesIO();pd.DataFrame([{'keyword':'tariff'}]).to_excel(raw,index=False);data=raw.getvalue()
        svc=MagicMock();meta={'mimeType':XLSX,'parents':['folder'],'size':len(data),'md5Checksum':hashlib.md5(data).hexdigest()}
        svc.files().get().execute.return_value=meta;svc.files().get_media().execute.return_value=data
        with tempfile.TemporaryDirectory() as d,patch.dict(os.environ,{'GTI_DRIVE_FOLDER_ID':'folder'}),patch('gti_drive_config.CONFIG',{'keyword.xlsx':'id'}):
            fetch_configs(Path(d),svc);self.assertEqual((Path(d)/'keyword.xlsx').read_bytes(),data)
            svc.files().get_media().execute.return_value=b'bad'
            with self.assertRaisesRegex(RuntimeError,'CHECKSUM'):fetch_configs(Path(d),svc)
            self.assertEqual((Path(d)/'keyword.xlsx').read_bytes(),data)
    def test_wrong_folder_rejected_before_download(self):
        svc=MagicMock();svc.files().get().execute.return_value={'mimeType':XLSX,'parents':['other']}
        with tempfile.TemporaryDirectory() as d,patch.dict(os.environ,{'GTI_DRIVE_FOLDER_ID':'folder'}),patch('gti_drive_config.CONFIG',{'keyword.xlsx':'id'}):
            with self.assertRaisesRegex(RuntimeError,'INVALID_DRIVE_CONFIG'):fetch_configs(Path(d),svc)
            self.assertFalse((Path(d)/'keyword.xlsx').exists())

if __name__=='__main__':unittest.main()
