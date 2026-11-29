from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

import pandas as pd


def latest_report_day(paths: list[Path]) -> pd.Timestamp:
    dates = []
    for path in paths:
        if not path.exists():
            raise FileNotFoundError(f"필수 입력파일이 없습니다: {path}")
        frame = pd.read_excel(path)
        for col in ("Publish Date", "Date"):
            if col in frame:
                values = pd.to_datetime(frame[col], errors="coerce").dropna()
                if not values.empty:
                    dates.append(values.max())
                break
    if not dates:
        raise RuntimeError("입력 Excel에서 Publish Date 또는 Date를 찾지 못했습니다.")
    return max(dates).normalize()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--base", default=r"C:\GTI_REBUILD")
    args = parser.parse_args()
    base = Path(args.base)
    engine = base / "5.GTI_Mail_Engine.py"
    reg = base / "4-1.regulation_ai_summary.xlsx"
    news = base / "4-2.news_ai_summary.xlsx"
    report_day = latest_report_day([reg, news])
    run_day = report_day + pd.Timedelta(days=1)
    output = base / "GTI_95_TEST"
    env = os.environ.copy()
    env["GTI_BASE_DIR"] = str(base)
    env["GTI_TEST_NOW"] = f"{run_day:%Y-%m-%d}T09:00:00+09:00"
    cmd = [
        sys.executable, str(engine), "--preview", "--no-email",
        "--date", f"{run_day:%Y-%m-%d}",
        "--regulation-input", str(reg), "--news-input", str(news),
        "--output-dir", str(output),
    ]
    completed = subprocess.run(cmd, env=env, check=False)
    if completed.returncode:
        raise SystemExit(completed.returncode)
    html_path = output / f"[GTI Radar] Global Trade Intelligence({run_day:%Y-%m-%d}).html"
    xlsx_path = output / f"[GTI Radar] Global Trade Intelligence({run_day:%Y-%m-%d}).xlsx"
    html = html_path.read_text(encoding="utf-8")
    required = [
        "1. 요약", "2. Samsung Action Queue", "3. 핵심 정책 분석",
        "4. Samsung Customs Watch", "5. Global Context Radar", "6. 수집·검증 상태",
    ]
    missing = [title for title in required if title not in html]
    if missing:
        raise RuntimeError(f"HTML 고정 섹션 누락: {missing}")
    summary = pd.read_excel(xlsx_path, sheet_name="Executive Summary")
    metrics = dict(zip(summary["Metric"], summary["Value"]))
    print("GTI 95 OFFLINE PREVIEW VERIFY OK")
    print(f"Report date: {run_day:%Y-%m-%d}")
    print(
        "Rows: "
        f"Action={metrics.get('Action Queue', 0)} / "
        f"Core={metrics.get('Core Policy', 0)} / "
        f"Watch={metrics.get('Samsung Watch', 0)} / "
        f"Context={metrics.get('Global Context', 0)}"
    )
    print(f"Output: {output}")
    print("No email was sent and cumulative history was not changed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
