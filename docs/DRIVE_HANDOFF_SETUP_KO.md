# GitHub → Drive → ChatGPT 운영 연결

현재 변경은 PR의 시험 준비본입니다. 인증 후 병합해야 매일 예약 실행에 적용됩니다.
GitHub는 4-1 법규 분석·3-2 뉴스 병합까지 실행합니다. 4-2 뉴스 AI와 Step5·SMTP 메일은 실행하지 않습니다.
ChatGPT의 매일 06:00 KST 작업이 분석·HTML/XLSX·Drive 저장·Gmail 발송을 담당합니다.

## 1. Google 인증 (개인 PC에서 한 번)
ChatGPT에 연결한 Google 계정 권한이 GitHub에 자동 전달되지는 않습니다.
Google Cloud 프로젝트에서 Drive API를 활성화하고 OAuth 동의 화면을 설정합니다.
개인 Google 계정은 External, 자신의 계정을 테스트 사용자로 등록합니다.
OAuth 클라이언트를 Desktop app으로 만들어 JSON을 PC의 비공개 폴더에 받습니다.
기존 GTI_Automation 폴더를 조회·업로드하기 위해 이 도구는 Drive 권한을 요청합니다.
서비스 계정은 사용하지 않습니다.

PR 브랜치의 gti_drive_authorize.py를 PC에 내려받은 뒤 PowerShell에서 실행합니다.

```powershell
& "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe" -m pip install google-auth-oauthlib
& "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe" .\gti_drive_authorize.py --client .\credentials.json --output .\gti_drive_auth_private.json
```

브라우저에서 GTI_Automation을 소유한 Google 계정으로 승인합니다.
생성된 gti_drive_auth_private.json 내용 전체를 GitHub 저장소 Settings → Secrets and variables → Actions → New repository secret에 넣습니다.
이름은 `GTI_DRIVE_AUTH_JSON`입니다. JSON은 이 대화·저장소·Artifacts에 올리지 않습니다.
테스트 상태의 External 앱은 refresh token이 7일 만료될 수 있습니다. 정기 운영 전 OAuth 게시 상태와 Google의 검증 요구를 확인합니다.

## 2. GitHub 시험
PR 브랜치에서 Actions → GTI Inputs to Drive → Run workflow를 실행합니다.
기존 NAVER_CLIENT_ID·NAVER_CLIENT_SECRET·GEMINI_API_KEY는 그대로 필요합니다.
메일 설정은 사용하지 않으며 GTI_SEND_EMAIL=false로 고정됩니다.
업로드 두 파일을 검증한 뒤 `gti_github_input_ready.json`의 status가 READY인지 확인합니다.
파일명은 날짜·run ID·attempt가 포함되며 과거 입력을 덮어쓰지 않습니다.
동일 실행 재시도는 동일 이름의 파일을 갱신해 중복 생성을 막습니다.
부분 업로드 실패 시 READY가 발행되지 않으며 작업은 실패합니다.
실행 로그·당일 결과는 Artifacts에 남습니다. 인증 JSON은 환경변수로만 사용합니다.

## 3. 정기 운영 전환
시험 성공 후 PR을 main에 병합합니다. 기존 동일 workflow를 대체하므로 이중 예약을 만들지 않습니다.
예약 05:17 KST는 유지했습니다. 06:00 전에 READY가 도착하는지 실제 수행시간으로 확인해야 합니다.
GitHub 예약 지연·수집 지연이 있으면 06:00 분석 입력이 미수신일 수 있습니다. 필요시 분석 시간을 조정합니다.
전환 뒤 PC의 GTI Drive Bridge 5min 입력 업로드는 중지해 생산자를 GitHub로 통일합니다.
중지 명령: `Disable-ScheduledTask -TaskName "GTI Drive Bridge 5min"`
이 작업은 결과 PC 회수도 담당하므로 중지하면 PC 자동 다운로드도 멈춥니다. Drive·메일 수신은 PC 없이 작동합니다.
기존 PC GTI Daily Pipeline 0517도 병행 실행하지 않도록 전환 시 중지합니다.

## 4. ChatGPT 입력 계약
GitHub 운영 시 marker의 producer=github-actions, status=READY, report_date=당일 및 window_start/end를 먼저 확인합니다.
marker에 지정된 정확한 4-1·3-2 파일 ID/이름·행수·크기·가능하면 md5를 대조합니다.
수정일이 가장 최근인 임의 파일이나 과거 marker를 당일 입력으로 쓰지 않습니다.
UPLOADING·미수신·검증불일치는 정상 보고서 발송 조건이 아닙니다.
PC 생산자와 GitHub 생산자가 동시에 보이면 임의로 혼합하지 않습니다.

참조: https://developers.google.com/workspace/drive/api/quickstart/python

## 최신 PC 운영본 반영 (2026-11-29)
첨부 GTI_Current_Code_20261129_231532.zip의 22개 파일로 실행 코드·모듈·설정을 갱신했습니다.
Excel 설정 sites.xlsx·keyword.xlsx·gti_master.xlsx는 공개 저장소 대신 GTI_Automation 폴더의 GTI_Config_ 이름 원본을 읽습니다. gti_drive_config.py가 폴더·MIME·크기·MD5·필수 헤더를 검증하고 러너 C:\Temp에 저장합니다. API 인증정보는 기존 GTI_DRIVE_AUTH_JSON Secret을 사용합니다. 추가 Secret은 필요 없습니다.
기존 PC 원본은 변경하지 않았습니다. Drive 설정 원본은 재실행 시 직접 수정하지 않고 다운로드 사본으로 수집합니다.
