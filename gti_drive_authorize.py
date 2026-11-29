"""One-time local OAuth consent. Never run inside GitHub Actions."""
import argparse
from pathlib import Path

def main():
    from google_auth_oauthlib.flow import InstalledAppFlow
    p = argparse.ArgumentParser()
    p.add_argument('--client', required=True)
    p.add_argument('--output', default='gti_drive_auth_private.json')
    args = p.parse_args()
    target = Path(args.output)
    if target.exists():
        p.error('Output already exists; choose another private output path')
    flow = InstalledAppFlow.from_client_secrets_file(args.client, ['https://www.googleapis.com/auth/drive'])
    creds = flow.run_local_server(port=0, access_type='offline', prompt='consent')
    if not creds.refresh_token:
        raise RuntimeError('No refresh token received')
    target.write_text(creds.to_json(), encoding='utf-8')
    print('Authorization saved locally. Paste its contents into GitHub Secret GTI_DRIVE_AUTH_JSON; do not upload this file.')

if __name__ == '__main__':
    main()
