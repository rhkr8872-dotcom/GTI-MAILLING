"""Run the existing pipeline through 4-1 and 3-2 only; never send mail."""
import argparse
import importlib.util
import os
from pathlib import Path
import sys
import time


def load_pipeline(base):
    sys.path.insert(0, str(base))
    spec = importlib.util.spec_from_file_location('gti_pipeline', base / '7.run_gti_pipeline.py')
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def main():
    os.environ['GTI_SEND_EMAIL'] = 'false'
    base = Path(os.environ.get('GTI_BASE_DIR', r'C:\Temp'))
    from gti_drive_upload import make_service
    from gti_drive_config import fetch_configs
    service = make_service()
    fetch_configs(base, service)
    pipeline = load_pipeline(base)
    # Keep collection, regulation AI and merge behavior; skip news AI + Step5.
    pipeline.NEWS_POST_STEPS = [s for s in pipeline.NEWS_POST_STEPS if s.name != 'NEWS_4_2_AI']
    started = time.time()
    args = argparse.Namespace(no_archive=False, skip_mail=True, regulation_only=False,
                              news_only=False, dry_run=False, force_rerun=False)
    with pipeline.process_lock(pipeline.PIPELINE_LOCK_FILE):
        rc = pipeline.run_pipeline(args)
    if rc:
        return rc
    from gti_drive_upload import publish
    # The configuration connection has been idle throughout collection.
    service.close()
    publish(base, started)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
