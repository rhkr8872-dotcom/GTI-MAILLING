# -*- coding: utf-8 -*-
"""Deterministic protection and Samsung-customs analysis for official policy posts.

This module does not decide Direct impact.  It prevents a new official customs
policy from disappearing when an attachment cannot be parsed, and supplies a
grounded review path for Samsung Electronics customs operations.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from urllib.parse import parse_qs, urlparse


def _s(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


OFFICIAL_HOST_RE = re.compile(
    r"(?:^|\.)(?:customs\.go\.kr|unipass\.customs\.go\.kr|law\.go\.kr|"
    r"opinion\.lawmaking\.go\.kr|gwanbo\.go\.kr|motie\.go\.kr|moef\.go\.kr|"
    r"federalregister\.gov|govinfo\.gov|ustr\.gov|cbp\.gov|usitc\.gov|bis\.gov|"
    r"trade\.gov|dgft\.gov\.in|cbic\.gov\.in|taxation-customs\.ec\.europa\.eu|"
    r"eur-lex\.europa\.eu)$",
    re.I,
)

OFFICIAL_OWNER_RE = re.compile(
    r"관세청|관세법령|유니패스|국가법령정보센터|국회의안|입법지원|법제처|관보|"
    r"산업통상|재정경제부|기획재정부|customs|cbp|ustr|usitc|bis|department of commerce|"
    r"federal register|dgft|cbic|taxud|european commission",
    re.I,
)

CUSTOMS_DOMAIN_RE = re.compile(
    r"관세평가|과세가격|관세|통관|세관|보세|보세사|수입신고|수출신고|납세신고|"
    r"품목분류|hs\s*(?:code|코드)|원산지|fta|관세환급|환급특례|외국환거래규정|"
    r"수출입대금|대외무역법|수출통제|전략물자|반덤핑|덤핑방지|상계관세|세이프가드|"
    r"customs valuation|customs|tariff|bonded|duty drawback|rules? of origin|"
    r"export control|anti-?dumping|countervailing|safeguard",
    re.I,
)

POLICY_ACTION_RE = re.compile(
    r"제정|개정|일부개정|전부개정|시행|공포|발효|입법예고|행정예고|개정안|법률안|"
    r"고시|공고|훈령|예규|조사\s*개시|예비판정|최종판정|부과|폐지|변경|"
    r"enact|amend|effective|enter(?:ed)? into force|proposed|proposal|notice|rule|"
    r"investigation initiated|preliminary determination|final determination|imposed|revoked",
    re.I,
)

ADMIN_NOISE_RE = re.compile(
    r"채용|합격자|인사|승진|입찰|교육생\s*모집|행사\s*안내|조직개편|직제|정원|"
    r"recruitment|tender|ceremony|training registration",
    re.I,
)


def exact_official_document_url(value: object) -> bool:
    url = _s(value)
    if not url.startswith(("http://", "https://")):
        return False
    try:
        parsed = urlparse(url)
    except Exception:
        return False
    host = (parsed.hostname or "").lower()
    if not OFFICIAL_HOST_RE.search(host):
        return False
    path = (parsed.path or "/").rstrip("/").lower()
    query = {k.lower(): v for k, v in parse_qs(parsed.query).items()}
    if path in {"", "/", "/documents", "/notices", "/notifications"}:
        return False
    if re.search(r"/(?:search|press-releases?|news|documents/search)$", path):
        return False
    if "frontmatter" in path:
        return False
    if re.search(
        r"(?:\.pdf$|/documents/\d{4}/\d{2}/\d{2}/[^/]+/[^/]+$|/document/[^/]+$|"
        r"/viewnotice/[^/]+$|/viewlaw/[^/]+$|/lawinfo/[^/]+$|/notice/[^/]+$|"
        r"/notification/[^/]+$|/notifications/[^/]+/[^/]+$|"
        r"/gcom/nsmlmsts/out/\d+/detailrp$|/admRulInfoP\.do$|/selectNttInfo\.do$)",
        path,
        re.I,
    ):
        return True
    id_keys = {
        "id", "documentid", "noticeid", "lawid", "seq", "ntt_id", "nttsn",
        "board_seq", "article_no", "admrulseq", "admrulseq", "billno", "billid",
    }
    return any(k in id_keys and any(_s(v) for v in values) for k, values in query.items())


@dataclass(frozen=True)
class PolicyProtection:
    protected: bool
    official: bool
    material: bool
    action: bool
    topic: str
    samsung_impact_path: str
    recommended_action: str
    verification_needed: str
    reason: str


def classify_official_customs_policy(row: object) -> PolicyProtection:
    get = row.get if hasattr(row, "get") else lambda key, default="": default
    headline = _s(get("Headline", get("title", "")))
    agency = _s(get("Agency", get("agency", "")))
    source = _s(get("Source", get("source", "")))
    urls = [_s(get(c, "")) for c in ("OfficialURL", "OfficialSourceURL", "URL", "url", "original_url")]
    body = " ".join(_s(get(c, "")) for c in (
        "article_body", "regulation_fallback_body", "Direct Evidence", "Article Body Evidence", "Evidence"
    ))
    title_meta = " ".join([headline, agency, source] + urls)
    all_text = " ".join([title_meta, body])
    official = bool(OFFICIAL_OWNER_RE.search(title_meta)) or any(exact_official_document_url(u) for u in urls)
    material = bool(CUSTOMS_DOMAIN_RE.search(all_text))
    action = bool(POLICY_ACTION_RE.search(all_text))
    noise = bool(ADMIN_NOISE_RE.search(headline)) and not material
    explicit_protected = _s(get("ProtectedCustomsPolicyFlag", "")).upper() in {
        "Y", "YES", "TRUE", "1"
    }
    official_candidate = _s(get("OfficialPolicyCandidateFlag", "")).upper() in {
        "Y", "YES", "TRUE", "1"
    }
    # Candidate means "analyse and account for", not "force into report".
    # Protection still requires an explicit upstream decision or the
    # deterministic official + customs-material + policy-action contract.
    upstream_protected = explicit_protected
    # STEP3-1 has already applied this same deterministic contract to a newly
    # discovered identity.  Downstream extraction can lose URL/body columns;
    # it must not erase that protection merely because the attachment failed.
    protected = upstream_protected or (official and material and action and not noise)

    upstream_topic = _s(get("ProtectedCustomsPolicyTopic", ""))
    if upstream_topic == "CUSTOMS_VALUATION" or re.search(r"관세평가|과세가격|customs valuation", all_text, re.I):
        topic = "CUSTOMS_VALUATION"
        impact = "수입 과세가격 산정, 특수관계자 거래, 로열티·가산요소 및 가격신고 증빙 기준에 영향을 줄 수 있습니다."
        action_text = "본사 관세팀이 개정 전후표를 확인하고 해외법인 과세가격 SOP·이전가격 자료·신고 체크리스트 영향 여부를 점검합니다."
        verify = "개정 조문·시행일·경과조치 | 특수관계·로열티·가산요소 적용범위 | 영향 법인·거래"
    elif upstream_topic == "BONDED_OPERATION" or re.search(r"보세사|보세", all_text, re.I):
        topic = "BONDED_OPERATION"
        impact = "보세공장·보세창고 운영, 보세사 배치·교육·징계 및 내부통제 절차에 영향을 줄 수 있습니다."
        action_text = "국내 보세사업장과 관세팀이 보세사 등록·교육·근무관리 및 보세운영 SOP의 개정 필요 여부를 확인합니다."
        verify = "시행일·경과조치 | 대상 보세구역·보세사 | 등록·교육·징계 변경사항"
    elif upstream_topic == "FOREIGN_TRADE_ACT" or re.search(r"대외무역법", all_text, re.I):
        topic = "FOREIGN_TRADE_ACT"
        impact = "수출입 승인, 전략물자·수출통제 또는 무역거래 의무의 실질 변경 여부에 따라 본사와 해외법인 업무에 영향을 줄 수 있습니다."
        action_text = "개정 조문을 대외무역법 현행 조문과 비교해 수출입 승인·전략물자·거래증빙의 실질 변경인지 확인합니다."
        verify = "개정 조문·제안이유 | 수출입 승인·전략물자 관련 여부 | 시행일·적용 대상"
    elif upstream_topic == "HS_CLASSIFICATION" or re.search(r"품목분류|hs\s*(?:code|코드)", all_text, re.I):
        topic = "HS_CLASSIFICATION"
        impact = "HS Master, 수입·수출 신고 세번, 관세율 및 원산지 판정에 영향을 줄 수 있습니다."
        action_text = "대상 물품·변경 전후 HS와 삼성 Item Master를 대조하고 신고 세번 변경 필요 여부를 확인합니다."
        verify = "대상 물품 | 변경 전후 HS | 시행일·경과조치 | 삼성 Item Master 매핑"
    else:
        topic = "CUSTOMS_POLICY"
        impact = "삼성전자 본사·해외법인의 수입·수출통관, 신고·증빙 또는 관세비용에 영향을 줄 수 있습니다."
        action_text = "공식 원문의 개정 전후 조문과 적용범위를 확인해 관련 법인·품목·HS·거래경로를 매핑합니다."
        verify = "개정 조문·시행일 | 대상 법인·품목·HS | 신고·증빙·비용 영향"

    reason_parts = []
    if explicit_protected: reason_parts.append("UPSTREAM_PROTECTED")
    if official_candidate: reason_parts.append("UPSTREAM_OFFICIAL_POLICY_CANDIDATE")
    if official: reason_parts.append("OFFICIAL_SOURCE")
    if material: reason_parts.append("CUSTOMS_DOMAIN")
    if action: reason_parts.append("POLICY_ACTION")
    if noise: reason_parts.append("ADMIN_NOISE")
    return PolicyProtection(
        protected, official, material, action, topic, impact, action_text, verify,
        ";".join(reason_parts) or "NO_PROTECTION",
    )
