from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

import pandas as pd


ENGINE_PATH = Path(__file__).with_name("5.GTI_Mail_Engine.py")
sys.path.insert(0, str(ENGINE_PATH.parent))
SPEC = importlib.util.spec_from_file_location("gti_mail_engine", ENGINE_PATH)
assert SPEC and SPEC.loader
ENGINE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(ENGINE)


def test_pending_antidumping_notice_is_context_not_watch() -> None:
    row = {
        "Content Type": "Regulation",
        "Headline": "재정경제부공고제2026-263호(중국 및 대만산 고체 수산화나트륨 잠정덤핑방지관세 부과 행정예고)",
        "Agency": "재정경제부",
        "Source": "대한민국 전자관보",
        "URL": "https://gwanbo.go.kr/example/2026-263",
        "OfficialURL": "https://gwanbo.go.kr/example/2026-263",
        "Date": "2026-10-18",
        "Body Verified": "N",
        "EvidenceGateFlag": "N",
        "PolicyDeltaFlag": "N",
        "SamsungTradeGateFlag": "N",
        "CustomsCaseFlag": "N",
        "AIRelevant": "Y",
        "ReportLayer": "EXCLUDED",
        "DecisionStatus": "Excluded",
        "Importance Score": 80,
    }
    visible, layers = ENGINE.classify_report_layers(pd.DataFrame([row]))
    ENGINE.validate_final_contract(visible, layers)

    assert len(layers["watch"]) == 0
    assert len(layers["context"]) == 1
    assert layers["context"].iloc[0]["EvidenceStatus"] == "OFFICIAL_PENDING"
    assert len(layers["excluded"]) == 0


if __name__ == "__main__":
    test_pending_antidumping_notice_is_context_not_watch()
    print("PENDING REGULATION CONTRACT PASS: context=1 / watch=0 / excluded=0")
