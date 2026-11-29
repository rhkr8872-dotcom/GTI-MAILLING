import importlib.util
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import patch
import pandas as pd
import gti_drive_upload as upload

class Validation(unittest.TestCase):
    def test_old_or_missing_pair_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaisesRegex(RuntimeError, 'MISSING_OR_STALE'):
                upload.validate_pair(Path(d), time.time())
    def test_zero_regulation_is_valid_but_schema_required(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d); started = time.time()-1
            for n in upload.NAMES:
                pd.DataFrame(columns=['Headline','URL']).to_excel(root/n,index=False)
            self.assertEqual([n for _,n in upload.validate_pair(root,started)],[0,0])
            pd.DataFrame(columns=['Wrong']).to_excel(root/upload.NAMES[0],index=False)
            with self.assertRaisesRegex(RuntimeError, 'INVALID_INPUT_SCHEMA'):
                upload.validate_pair(root,started)
    def test_duplicate_names_fail_closed(self):
        from unittest.mock import MagicMock
        service=MagicMock(); service.files().list().execute.return_value={'files':[{'id':'a'},{'id':'b'}]}
        with self.assertRaisesRegex(RuntimeError, 'DUPLICATE'):
            upload.find_one(service,'folder','file')
    def test_ready_not_published_after_partial_failure(self):
        import sys, types
        from datetime import datetime, timezone
        w=types.ModuleType('gti_report_window');w.report_window=lambda:(datetime(2026,11,28,5,tzinfo=timezone.utc),datetime(2026,11,29,5,tzinfo=timezone.utc))
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);paths=[]
            for n in upload.NAMES:
                p=root/n;p.write_bytes(b'xlsx');paths.append((p,1))
            seen=[]
            def put(service,folder,name,data,mime):
                if name==upload.MARKER:
                    import json
                    seen.append(json.loads(data)['status']);return {}
                raise RuntimeError('simulated upload failure')
            with patch.dict(sys.modules,{'gti_report_window':w}),patch.dict('os.environ',{'GTI_DRIVE_FOLDER_ID':'folder'}),patch.object(upload,'validate_pair',return_value=paths),patch.object(upload,'put',side_effect=put):
                with self.assertRaisesRegex(RuntimeError,'simulated'):
                    upload.publish(root,0,service=object())
            self.assertEqual(seen,['UPLOADING'])

if __name__=='__main__':unittest.main()
