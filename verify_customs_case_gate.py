# -*- coding: utf-8 -*-
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

import pandas as pd

BASE = Path(r"C:\Temp")
sys.path.insert(0, str(BASE))
engine_path = BASE / "5.GTI_Mail_Engine.py"
spec = importlib.util.spec_from_file_location("gti_mail_engine_verify", engine_path)
module = importlib.util.module_from_spec(spec)
assert spec and spec.loader
spec.loader.exec_module(module)

common = {
    "Content Type": "News", "Date": "2026-09-21", "Publish Date": "2026-09-21",
    "Country": "대한민국", "Agency": "관세청", "PolicyDeltaFlag": "N",
    "EvidenceGateFlag": "Y", "ReportLayer": "EXCLUDED", "DecisionStatus": "Excluded",
    "ExecutiveScore": 80, "EventDuplicateCount": 0, "URL": "",
}
rows = pd.DataFrame([
    {
        **common,
        "Headline": "5천억대 이차전지·제조설비 불법 수출업체 적발",
        "Article Body Evidence": "관세청은 이차전지 및 제조설비 우회 수출 업체를 적발했다.",
    },
    {
        **common,
        "Headline": "관세율 3%p 갈라놓은 건 '센서 하나'…반도체 냉각장치 품목분류",
        "Article Body Evidence": "관세청 품목분류 결정과 세번에 따라 반도체 냉각장치 관세율이 달라졌다.",
    },
    {
        **common,
        "Headline": "수입 소고기 가격 전망",
        "Article Body Evidence": "농축산물 수입 가격 전망 기사이다.",
    },
])

_, layers = module.classify_report_layers(rows)
watch = layers["watch"]
excluded = layers["excluded"]
expected = {
    "5천억대 이차전지·제조설비 불법 수출업체 적발",
    "관세율 3%p 갈라놓은 건 '센서 하나'…반도체 냉각장치 품목분류",
}
actual = set(watch.get("Headline", pd.Series(dtype=str)).astype(str))
if not expected.issubset(actual):
    raise SystemExit(f"CUSTOMS CASE GATE FAIL: missing={sorted(expected-actual)}")
if "수입 소고기 가격 전망" in actual:
    raise SystemExit("CUSTOMS CASE GATE FAIL: unrelated food item entered Samsung Watch")
if not watch.get("CustomsCaseFlag", pd.Series(dtype=str)).eq("Y").all():
    raise SystemExit("CUSTOMS CASE GATE FAIL: protected rows not flagged")
print(f"CUSTOMS CASE GATE PASS: watch={len(watch)} / excluded={len(excluded)}")

