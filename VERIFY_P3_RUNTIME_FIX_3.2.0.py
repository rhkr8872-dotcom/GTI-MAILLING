from __future__ import annotations

import os
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parent


def test_github_utc_to_kst_window() -> None:
    sys.path.insert(0, str(ROOT))
    from gti_report_window import previous_kst_day_mask

    github_now = datetime(2026, 9, 27, 21, 13, tzinfo=timezone.utc)
    values = pd.Series(["2026-09-26 23:59:59", "2026-09-27 00:00:00", "2026-09-27 23:59:59"])
    mask, _, start, end = previous_kst_day_mask(values, now=github_now)
    assert str(start) == "2026-09-27 00:00:00"
    assert str(end) == "2026-09-28 00:00:00"
    assert mask.tolist() == [False, True, True]


def test_step3_zero_rows_keep_headers() -> None:
    with tempfile.TemporaryDirectory() as td:
        base = Path(td)
        pd.DataFrame(
            [{
                "date": "2026-09-27",
                "title": "직원 체육대회 안내",
                "url": "https://example.com/non-customs",
                "source": "Example",
                "agency": "Example Agency",
            }]
        ).to_excel(base / "1-1.regulation_raw.xlsx", index=False)
        pd.DataFrame({"keyword": ["관세"]}).to_excel(base / "keyword.xlsx", index=False)

        env = os.environ.copy()
        env["GTI_BASE_DIR"] = str(base)
        env.pop("GEMINI_API_KEY", None)
        proc = subprocess.run(
            [sys.executable, str(ROOT / "3-1.regulation_merge.py")],
            cwd=ROOT,
            env=env,
            text=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            check=False,
        )
        assert proc.returncode == 0, proc.stdout
        for name in (
            "3-1.regulation_summary.xlsx",
            "3-1.regulation_article_summary.xlsx",
            "3-1.regulation_cumulative.xlsx",
        ):
            df = pd.read_excel(base / name)
            assert len(df) == 0, name
            assert len(df.columns) > 0, f"{name}: no columns"
            assert "Date" in df.columns and "Headline" in df.columns and "URL" in df.columns


if __name__ == "__main__":
    test_github_utc_to_kst_window()
    print("PASS: GitHub UTC -> prior KST day")
    test_step3_zero_rows_keep_headers()
    print("PASS: STEP3-1 zero rows preserve Excel headers")
    print("GTI P3 RUNTIME FIX 3.2.0: ALL TESTS PASSED")
