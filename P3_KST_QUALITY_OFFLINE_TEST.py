"""Offline regression tests for KST report windows and final quality gates."""
from __future__ import annotations

import importlib.util
import os
import sys
import types
import unittest
from datetime import datetime
from pathlib import Path

import pandas as pd

from gti_report_window import previous_kst_day_mask, previous_kst_day_window
from gti_quality_contract import event_key, policy_family


ROOT = Path(__file__).resolve().parent


def load_script(name: str, filename: str):
    spec = importlib.util.spec_from_file_location(name, ROOT / filename)
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


mail = load_script("gti_mail_engine_test", "5.GTI_Mail_Engine.py")
sys.modules.setdefault("requests", types.SimpleNamespace())
news_ai = load_script("gti_news_ai_test", "4-2.news_ai_analysis.py")


class KstWindowTests(unittest.TestCase):
    def setUp(self):
        os.environ["GTI_NOW"] = "2026-09-22T06:10:00"

    def test_previous_kst_calendar_day(self):
        start, end = previous_kst_day_window()
        self.assertEqual(str(start), "2026-09-21 00:00:00")
        self.assertEqual(str(end), "2026-09-22 00:00:00")

    def test_date_only_regulation_is_retained(self):
        values = pd.Series(["2026-09-21", "2026-09-20", "2026-09-22 00:01:00"])
        mask, _, _, _ = previous_kst_day_mask(values)
        self.assertEqual(mask.tolist(), [True, False, False])


class QualityGateTests(unittest.TestCase):
    def test_known_duplicate_families(self):
        fixtures = [
            ("관세청, 신고 포상금 상한액 없앤다", "KR_CUSTOMS_REPORTING_REWARD_REFORM_2026"),
            ("제주 농어민 CPTPP 가입 논의 중단 촉구", "KR_CPTPP_JEJU_AGRI_OPPOSITION_2026"),
            ("이차전지·제조설비 4800억 우회수출 적발", "KR_BATTERY_TRANSSHIPMENT_ENFORCEMENT_2026"),
            ("EU-필리핀 FTA 기본 합의 도달", "EU_PHILIPPINES_FTA_NEGOTIATION_2026"),
            ("EU Customs Reform in force", "EU_CUSTOMS_REFORM_EFFECTIVE_2026"),
            ("EU 변압기 코어 잠정 세이프가드", "EU_TRANSFORMER_CORE_SAFEGUARD_2026"),
        ]
        for headline, expected in fixtures:
            row = pd.Series({"Headline": headline, "Article Body Evidence": headline})
            self.assertEqual(event_key(row), expected)
            self.assertEqual(mail._canonical_policy_family(row), expected)

    def test_policy_family_uses_current_subject(self):
        self.assertEqual(policy_family(pd.Series({"Headline": "관세청, 신고 포상금 상한액 없앤다"})), "CUSTOMS_PROCEDURE")
        self.assertEqual(policy_family(pd.Series({"Headline": "고기 든 라면 중국수출 식품안전 협력"})), "OTHER")
        self.assertEqual(policy_family(pd.Series({"Headline": "제주 농어민 CPTPP 가입 반발"})), "ORIGIN_FTA")

    def test_watch_requires_article_native_samsung_route(self):
        false_positive = pd.Series({
            "Headline": "고기 든 라면 중국수출 한중 협력 성과공유",
            "Article Body Evidence": "식품기업의 중국 수출 위생요건",
        })
        valid_watch = pd.Series({
            "Headline": "중국 배터리 원재료 수출통제 확대",
            "Article Body Evidence": "삼성SDI 배터리 생산용 원재료 수입 경로에 수출통제 영향",
        })
        self.assertFalse(mail._samsung_watch_scope(false_positive))
        self.assertTrue(mail._samsung_watch_scope(valid_watch))

    def test_provisional_safeguard_is_policy_delta(self):
        row = pd.Series({
            "Headline": "EU imposes provisional safeguard measures on GOES imports",
            "SummaryAI": "The European Commission introduced tariff-rate quotas for 155 days.",
            "Article Body Evidence": "The measures will apply from September 25, 2026 to February 26, 2027.",
            "Issue": "AD_CVD",
            "URL": "https://example.com/article",
        })
        flag, delta_type, _ = news_ai.policy_delta_gate(row)
        self.assertEqual(flag, "Y")
        self.assertEqual(delta_type, "CONFIRMED_DELTA")

        korean_title = row.copy()
        korean_title["Headline"] = "유럽, 변압기 속 철심까지 수입 제한"
        self.assertEqual(news_ai.policy_delta_gate(korean_title)[0], "Y")

    def test_fta_agreement_and_customs_reform_are_deltas(self):
        fta = pd.Series({
            "Headline": "EU-필리핀 FTA 기본 합의에 도달",
            "SummaryAI": "양측은 자유무역협정의 실질적인 합의에 도달했다.",
            "Issue": "ORIGIN_FTA",
            "URL": "https://example.com/fta",
        })
        reform = pd.Series({
            "Headline": "EU Customs Reform in force",
            "SummaryAI": "The Union Customs Code is effective for online sellers.",
            "Issue": "CUSTOMS",
            "URL": "https://example.com/customs",
        })
        self.assertEqual(news_ai.policy_delta_gate(fta)[0], "Y")
        self.assertEqual(news_ai.policy_delta_gate(reform)[0], "Y")


if __name__ == "__main__":
    unittest.main(verbosity=2)
