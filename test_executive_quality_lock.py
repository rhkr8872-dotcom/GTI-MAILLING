from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

import pandas as pd


ENGINE_PATH = Path(__file__).with_name("5.GTI_Mail_Engine.py")
sys.path.insert(0, str(ENGINE_PATH.parent))
SPEC = importlib.util.spec_from_file_location("gti_mail_engine_v5253", ENGINE_PATH)
assert SPEC and SPEC.loader
ENGINE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(ENGINE)


def row(headline: str, **values):
    base = {
        "Content Type": "News", "Headline": headline, "Country": "Global",
        "Article Body Evidence": headline, "Direct Evidence": headline,
        "Body Verified": "Y", "AIRelevant": "Y", "PolicyDeltaFlag": "N",
        "EvidenceGateFlag": "N", "SamsungTradeGateFlag": "N",
        "SamsungTransactionMapped": "N", "OfficialDocumentVerified": "N",
        "ReportLayer": "REFERENCE", "DecisionStatus": "Monitoring",
        "Summary": headline, "AI Analysis": headline, "Importance Score": 70,
        "URL": "https://example.com/item",
    }
    base.update(values)
    return base


def test_false_positive_watch_rows_leave_watch():
    rows = pd.DataFrame([
        row('베트남 ·유럽자유무역연합, FTA 체결 “시장 다각화”'),
        row('대중 대미 무역수지 4년만에 동반 흑자 유력 美 1000억弗 돌파 목전'),
        row('Chinese EV and Battery Makers Build 26 Plants in Europe, Sidestepping Tariffs'),
    ])
    _, layers = ENGINE.classify_report_layers(rows)
    assert len(layers["watch"]) == 0


def test_commentary_trade_balance_and_company_strategy_are_excluded():
    rows = pd.DataFrame([
        row('트럼프가 흔든 세계경제 자유무역의 종말과 각자도생, 한국의 생존 전략'),
        row('대중 대미 무역수지 4년만에 동반 흑자 유력'),
        row('BYD, 헝가리에 유럽 정복 전초기지 27% 관세 피해 현지생산 승부수'),
    ])
    visible, layers = ENGINE.classify_report_layers(rows)
    assert visible.empty
    assert len(layers["excluded"]) == 3


def test_event_families_collapse():
    rows = pd.DataFrame([
        row('중국 AI 태양광 핵심기술 40개 수출통제 추진 의견수렴'),
        row('China consults on export restrictions for 40 technologies'),
        row('베트남-EFTA, 14년 협상 끝 FTA 체결'),
        row('EFTA countries sign free-trade agreement with Vietnam'),
    ])
    collapsed = ENGINE._collapse_policy_events(rows.assign(_score=70))
    assert len(collapsed) == 2


def test_summary_and_fixed_six_sections():
    empty = pd.DataFrame()
    context = pd.DataFrame([row('중국 수출통제 개정안 의견수렴')])
    layers = {"action": empty, "core": empty, "watch": empty, "context": context, "excluded": empty}
    health = {"OK_NEW": 1, "NO_NEW": 0, "PARSE_ZERO": 0, "FAIL": 0, "OFFICIAL_PENDING": 1}
    lines = ENGINE.conclusion_lines(layers, health)
    assert lines[0] == '금일 공식 원문으로 확인된 신규 글로벌 관세·통상 정책은 없습니다.'
    html = ENGINE.build_html_v50(layers, '2026-10-21', health)
    headings = [
        '1. 요약', '2. Samsung Action Queue (0건)', '3. 핵심 정책 분석 (0건)',
        '4. Samsung Customs Watch (0건)', '5. Global Context Radar (1건)',
        '6. 수집·검증 상태',
    ]
    positions = [html.index(h) for h in headings]
    assert positions == sorted(positions)


if __name__ == "__main__":
    test_false_positive_watch_rows_leave_watch()
    test_commentary_trade_balance_and_company_strategy_are_excluded()
    test_event_families_collapse()
    test_summary_and_fixed_six_sections()
    print('V52.5.3 EXECUTIVE QUALITY CONTRACT PASS')
