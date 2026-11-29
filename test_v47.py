from __future__ import annotations

import importlib.util
from pathlib import Path
import sys
import types
import pandas as pd

# The unit tests exercise deterministic helpers only; network/HTML parsers are
# stubbed when the lightweight verification environment does not include them.
try:
    import requests  # noqa: F401
except ImportError:
    sys.modules["requests"] = types.SimpleNamespace(Session=object)
try:
    import bs4  # noqa: F401
except ImportError:
    stub = types.ModuleType("bs4")
    stub.BeautifulSoup = object
    sys.modules["bs4"] = stub

ROOT = Path(__file__).resolve().parent


def load(name: str, file: str):
    spec = importlib.util.spec_from_file_location(name, ROOT / file)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader
    spec.loader.exec_module(module)
    return module


reg = load("reg_merge_v47", "3-1.regulation_merge.py")
merge = load("news_merge_v47", "3-2.news_merge.py")
ai = load("news_ai_v47", "4-2.news_ai_analysis.py")
mail = load("mail_v47", "5.GTI_Mail_Engine.py")


def test_dgft_identity():
    a = pd.Series({
        "Headline": "Trade Notice No. 25/2026-27 Introduction of Open API Integration for Certificate of Origin",
        "URL": "https://content.dgft.gov.in/a/TN No. 25 dated 07.09.2026.pdf",
        "Agency": "DGFT",
    })
    b = pd.Series({
        "Headline": "25/2026-27 - Open API Integration for CoO",
        "URL": "https://content.dgft.gov.in/a/TN%20No.%2025%20dated%2007.09.2026.pdf",
        "Agency": "India DGFT",
    })
    assert reg.document_identity(a) == "DGFT:NOTICE:25/2026-27"
    assert reg.document_identity(a) == reg.document_identity(b)
    assert reg.regulation_event_key(a) == reg.regulation_event_key(b)


def test_policy_delta_gate():
    analysis = pd.Series({
        "Headline": "美中갈등에 관세율 오르자 韓, 베트남 우회수출 7.4%P 증가",
        "SummaryAI": "한국은행이 기존 관세의 무역전환 효과를 분석했다.",
        "Issue": "TARIFF",
    })
    dialogue = pd.Series({
        "Headline": "한국·베트남, 첫 수출통제 대화 개최",
        "SummaryAI": "양국이 협력 강화 방안을 논의했다.",
        "Issue": "EXPORT_CONTROL",
    })
    measure = pd.Series({
        "Headline": "미 상무부, 인도·인도네시아·라오스 태양광 셀 반덤핑 최종판정",
        "SummaryAI": "미 상무부가 최종판정을 발표하고 반덤핑 관세를 부과했다.",
        "Issue": "AD_CVD",
        "Official Evidence": "U.S. Department of Commerce final determination",
    })
    assert ai.policy_delta_gate(analysis)[:2] == ("N", "BACKGROUND_ANALYSIS")
    assert ai.policy_delta_gate(dialogue)[:2] == ("N", "EVENT_CONTEXT")
    assert ai.policy_delta_gate(measure)[0] == "Y"


def test_event_signature_and_official_source():
    a = pd.Series({"Headline": "Trump says US will remove tariff on Irish whiskey", "Country": "US, Ireland", "IssueKey": "TARIFF"})
    b = pd.Series({"Headline": "아일랜드 위스키 관세 철회 계획 발표", "Country": "미국, 아일랜드", "IssueKey": "TARIFF"})
    assert merge.canonical_event_signature(a) == merge.canonical_event_signature(b)
    official = pd.Series({"URL": "https://www.federalregister.gov/documents/2026/example"})
    assert ai.official_source_fields(official)[1] == "VERIFIED_EXACT"


def test_step5_preserves_reference():
    df = pd.DataFrame([{
        "Content Type": "News", "Body Verified": "Y", "ExecutiveTier": "EXECUTIVE",
        "ExecutiveScore": 90, "PolicyDeltaFlag": "N", "ReportLayer": "REFERENCE",
        "DirectConfirmedFlag": "N", "Policy Stage": "ENACTED_OR_EFFECTIVE",
    }])
    out = mail.enrich_decision_status(df)
    assert out.iloc[0]["ReportLayer"] == "REFERENCE"
    assert out.iloc[0]["PriorityEligible"] == "N"


if __name__ == "__main__":
    for fn in [test_dgft_identity, test_policy_delta_gate, test_event_signature_and_official_source, test_step5_preserves_reference]:
        fn()
        print(f"PASS {fn.__name__}")
