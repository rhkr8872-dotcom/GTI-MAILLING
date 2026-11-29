import pandas as pd

from gti_action_queue_contract import apply_action_queue_contract


def row(**kwargs):
    base = {
        "Content Type": "Regulation", "Body Verified": "Y",
        "PolicyDeltaFlag": "Y", "OfficialSourceFlag": "Y",
        "MappingStatus": "POLICY_REVIEW", "Headline": "관세 정책 변경",
    }
    base.update(kwargs)
    return base


def test_recruitment_is_excluded():
    out = apply_action_queue_contract(pd.DataFrame([row(Headline="부산세관 기간제 근로자 채용 공고")])).iloc[0]
    assert out["DecisionStatus"] == "Excluded"
    assert out["ActionQueueEligible"] == "N"


def test_policy_without_transaction_stays_radar():
    out = apply_action_queue_contract(pd.DataFrame([row(Headline="품목분류 변경고시")])).iloc[0]
    assert out["DecisionStatus"] == "Policy Radar"
    assert out["ActionQueueEligible"] == "N"


def test_confirmed_transaction_enters_queue():
    out = apply_action_queue_contract(pd.DataFrame([row(
        Headline="품목분류 변경고시", MappingStatus="MAPPED",
        MappedEntity="SEK", MappedHS="9032.20-0000", MappedProduct="압력조절기",
    )])).iloc[0]
    assert out["DecisionStatus"] == "Action Required"
    assert out["ActionQueueEligible"] == "Y"


def test_operation_requires_transaction_overlap():
    out = apply_action_queue_contract(pd.DataFrame([row(Headline="관세수납 일시정지 안내")])).iloc[0]
    assert out["DecisionStatus"] == "Operational Alert"
    assert out["ActionQueueEligible"] == "N"

