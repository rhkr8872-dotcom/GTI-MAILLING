# -*- coding: utf-8 -*-
"""GTI STEP5 v45 evidence-gated executive report engine.

One preparation path, one quality contract, one send path.  --preview and
--no-email never mutate cumulative history.
"""
from __future__ import annotations

import argparse
import html
import os
import re
import smtplib
import ssl
from functools import lru_cache
from urllib.parse import parse_qs, urlparse
from datetime import datetime, timedelta
from email.message import EmailMessage
from email.utils import formataddr
from pathlib import Path

import pandas as pd

from gti_quality_contract import apply_quality_contract, VERSION as CONTRACT_VERSION
from gti_report_window import kst_now, previous_kst_day_mask
from gti_regulation_policy_contract import (
    classify_official_customs_policy,
    exact_official_document_url as contract_exact_official_document_url,
)


BASE = Path(os.getenv("GTI_BASE_DIR", r"C:\Temp"))
OUT_DIR = Path(os.getenv("GTI_OUTPUT_DIR", str(BASE / "12345" / "c_type_outputs")))
NEWS_FILE = BASE / "4-2.news_ai_summary.xlsx"
NEWS_FALLBACK_FILE = BASE / "3-2.news_summary.xlsx"
REG_FILE = BASE / "4-1.regulation_ai_summary.xlsx"
REG_FALLBACK_FILE = BASE / "3-1.regulation_article_summary.xlsx"
OFFICIAL_CANDIDATE_FILE = BASE / "1.site_policy_candidates.xlsx"
CUM_FILE = BASE / "gti_news_cumulative.xlsx"
RECIPIENT_FILE = BASE / "00.xlsx"
SMTP_HOST = os.getenv("GTI_SMTP_HOST", "smtp.naver.com")
SMTP_PORT = int(os.getenv("GTI_SMTP_PORT", "465"))
SMTP_USER = os.getenv("GTI_SMTP_USER", "kch8872@naver.com").strip()
SMTP_PASS = (os.getenv("GTI_SMTP_PASS") or os.getenv("GTI_MAIL_PW") or "").strip()
MAPPING_MASTER = BASE / "gti_samsung_customs_mapping.xlsx"


def s(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


@lru_cache(maxsize=1)
def _allowed_samsung_entities() -> set[str]:
    """Return exact entity names governed by the Samsung mapping master.

    AI-generated business-unit descriptions are deliberately excluded.  If
    the master is unavailable, only the two unambiguous parent-company names
    are accepted; this fails closed instead of inventing an affiliate.
    """
    allowed = {"삼성전자", "samsung electronics"}
    if not MAPPING_MASTER.exists():
        return allowed
    try:
        master = pd.read_excel(MAPPING_MASTER, dtype=str).fillna("")
        entity_cols = [c for c in master.columns if re.search(r"entity|법인", s(c), re.I)]
        for col in entity_cols:
            for value in master[col].map(s):
                if value:
                    allowed.add(value.casefold())
    except Exception:
        pass
    return allowed


def _mapped_entity_allowed(value) -> bool:
    entity = s(value).casefold()
    return bool(entity) and entity in _allowed_samsung_entities()


def publication_date(v) -> str:
    """Return the source publication date used for sensing, never the run date."""
    dt = pd.to_datetime(v, errors="coerce")
    if pd.isna(dt):
        return "원문 게시일 확인 필요"
    if dt.hour or dt.minute or dt.second:
        return dt.strftime("%Y-%m-%d %H:%M")
    return dt.strftime("%Y-%m-%d")


def row_publication_date(row: pd.Series) -> str:
    for col in ("Publish Date", "Date", "Original Publish Date"):
        value = row.get(col, "")
        if value is not None and not pd.isna(value) and s(value):
            return publication_date(value)
    return "원문 게시일 확인 필요"


def regulation_event_key(row: pd.Series) -> str:
    """Preserve bill/document identity so same-title bills never collapse."""
    existing = s(row.get("EventKey"))
    identity = s(row.get("DocumentIdentity"))
    bill_no = re.sub(r"\.0$", "", s(row.get("BillNo")))
    url = s(row.get("URL"))
    bill_match = re.search(r"/out/(\d+)/", url)
    if identity:
        return identity.lower()
    if bill_no:
        return f"bill:{bill_no.lower()}"
    if bill_match:
        return f"bill:{bill_match.group(1)}"
    if existing:
        return existing
    headline = re.sub(r"\W+", "_", s(row.get("Headline")).lower())[:130]
    return f"REG_{headline}_{publication_date(row.get('Date'))}"


def read_excel_safe(path: Path) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame()
    try:
        df = pd.read_excel(path)
        df.columns = [s(c) for c in df.columns]
        return df
    except Exception as exc:
        raise RuntimeError(f"INPUT UNREADABLE: {path.name}: {type(exc).__name__}: {exc}") from exc


def within_24h(df: pd.DataFrame, now: datetime) -> tuple[pd.DataFrame, pd.DataFrame]:
    if df.empty:
        return df.copy(), df.copy()
    out = df.copy()
    col = "Publish Date" if "Publish Date" in out else "Date"
    keep, out["_published"], _, _ = previous_kst_day_mask(out.get(col), now=now)
    return out[keep].drop(columns="_published"), out[~keep].drop(columns="_published")


def has_substantive_text(value, headline="", min_chars: int = 45) -> bool:
    text = re.sub(r"\s+", " ", s(value)).strip()
    title = re.sub(r"\s+", " ", s(headline)).strip()
    if not text or len(text) < min_chars:
        return False
    if title and re.sub(r"\W+", "", text).lower() == re.sub(r"\W+", "", title).lower():
        return False
    return True


def normalize_regulation(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    out = df.copy()
    if "Headline" not in out:
        for c in ("Title", "Regulation", "제목"):
            if c in out:
                out["Headline"] = out[c]
                break
    for col in ("Headline", "Summary", "AI Analysis", "Action Plan", "Country", "Agency", "URL", "Date"):
        if col not in out: out[col] = ""
    # Preserve publication identity across STEP1, STEP3 and STEP4 schemas.
    # A missing generic Date column must not make an official candidate stale.
    date_blank = out["Date"].map(s).eq("")
    for source_col in ("Publish Date", "Original Publish Date", "published_at", "date"):
        if source_col in out:
            out.loc[date_blank, "Date"] = out.loc[date_blank, source_col]
            date_blank = out["Date"].map(s).eq("")
    # STEP1 official candidates may not have AI prose. Keep them auditable and
    # let the deterministic final policy gate decide visibility.
    weak_summary = ~out.apply(lambda r: has_substantive_text(r.get("Summary"), r.get("Headline")), axis=1)
    out.loc[weak_summary, "Summary"] = out.loc[weak_summary, "Headline"].map(
        lambda title: f"공식기관 게시목록에서 '{s(title)}' 정책 후보가 확인되었습니다. 상세 원문과 적용범위는 추가 검증이 필요합니다."
    )
    weak_analysis = ~out.apply(lambda r: has_substantive_text(r.get("AI Analysis"), r.get("Headline")), axis=1)
    out.loc[weak_analysis, "AI Analysis"] = (
        "공식 관세·통상 정책 후보입니다. 원문, 시행일, 대상 품목과 삼성전자 거래경로를 확인하기 전에는 직접 영향으로 확정하지 않습니다."
    )
    out["Content Type"] = "Regulation"
    verified = out.get("Body Verified", pd.Series("N", index=out.index)).astype(str).str.upper().eq("Y")
    score_source = out.get("Importance Score", pd.Series(70, index=out.index))
    score = pd.to_numeric(score_source, errors="coerce").fillna(70)
    out["ExecutiveScore"] = score.where(verified, score.clip(upper=59))
    out["ExecutiveTier"] = "WATCH"
    out.loc[verified & score.ge(85), "ExecutiveTier"] = "PRIORITY_WATCH"
    out["Original Publish Date"] = out["Date"].map(publication_date)
    out["EventKey"] = out.apply(regulation_event_key, axis=1)
    out["ContractReason"] = "공식 원문 검증 완료: 적용범위·시행일 및 삼성 거래 매핑 확인"
    out.loc[~verified, "ContractReason"] = "공식 게시물이나 원문 본문 미확인: 확인 완료 전 경영진 우선정책 승격 금지"
    out["SamsungDirectFlag"] = "N"
    out["DirectConfirmedFlag"] = "N"
    out["OfficialSourceFlag"] = "Y"
    for col in ("OfficialURL", "OfficialSourceStatus", "OfficialDocumentVerified"):
        if col not in out:
            out[col] = ""
        else:
            out[col] = out[col].astype("object")
    exact_document = out["URL"].map(_exact_official_document_url)
    out.loc[verified & exact_document, "OfficialURL"] = out.loc[verified & exact_document, "URL"]
    out.loc[verified & exact_document, "OfficialSourceStatus"] = "VERIFIED_EXACT"
    out.loc[verified & exact_document, "OfficialDocumentVerified"] = "Y"
    out["VerificationStatus"] = verified.map({True: "VERIFIED", False: "PENDING"})
    out["DecisionStatus"] = verified.map({True: "Urgent Verification", False: "Verification Pending"})
    out["PriorityEligible"] = (verified & score.ge(85)).map({True: "Y", False: "N"})
    return out


def load_regulation_union(primary: Path, fallbacks: tuple[Path, ...] | None = None) -> pd.DataFrame:
    """Union STEP4 analysis with earlier official-policy sensing ledgers.

    STEP5 is the final disposition layer, so an official candidate must not
    disappear merely because STEP4 selected a smaller subset. Canonical event
    collapse later removes duplicate publishers without losing provenance.
    """
    paths = (primary,) + (fallbacks or (REG_FALLBACK_FILE, OFFICIAL_CANDIDATE_FILE))
    frames: list[pd.DataFrame] = []
    seen_paths: set[str] = set()
    for path in paths:
        key = str(path).casefold()
        if key in seen_paths:
            continue
        seen_paths.add(key)
        frame = read_excel_safe(path)
        if frame.empty:
            continue
        frame = normalize_regulation(frame)
        frame["SensingInputSource"] = path.name
        frames.append(frame)
    return pd.concat(frames, ignore_index=True, sort=False) if frames else pd.DataFrame()


def _official_news_fallback_mask(frame: pd.DataFrame) -> pd.Series:
    """Select exact official customs/trade sources omitted by STEP4 review caps."""
    if frame.empty:
        return pd.Series(False, index=frame.index, dtype=bool)
    text = pd.Series("", index=frame.index, dtype="object")
    for col in ("Headline", "Agency", "URL", "OfficialURL", "OfficialSourceURL", "Article Body Evidence"):
        if col in frame:
            text = text + " " + frame[col].fillna("").astype(str)
    official = text.str.contains(
        r"customs\.go\.kr|taxation-customs\.ec\.europa\.eu|ec\.europa\.eu|"
        r"federalregister\.gov|cbic\.gov\.in|taxinformation\.cbic\.gov\.in|"
        r"mofcom\.gov\.cn|motir\.go\.kr|motie\.go\.kr|gwanbo\.go\.kr|"
        r"관세청|유럽연합\s*집행위원회|european\s+commission",
        regex=True, case=False, na=False,
    )
    material = text.str.contains(
        r"관세|통관|원산지|fta|자유무역|cbam|탄소국경|수출통제|전략물자|"
        r"반덤핑|상계관세|세이프가드|무역구제|tariff|customs|rules?\s+of\s+origin|"
        r"export\s+control|anti-?dumping|countervailing|trade\s+remedy",
        regex=True, case=False, na=False,
    )
    administrative = text.str.contains(
        r"인사|동정|채용|교육|연수|마라톤|아이디어\s*공모|이달의\s*관세인|"
        r"personnel|appointment|training|seminar|marathon",
        regex=True, case=False, na=False,
    )
    return official & material & ~administrative


def load_news_union(primary: Path, fallback: Path | None = None) -> pd.DataFrame:
    """Union the strict STEP4 lane with the broad STEP3 sensing lane.

    ``customs-news`` supplies the strict evidence gate while the wider
    ``GTI-MAILLING`` candidate universe is retained here.  Broad candidates
    are admitted only when article-native text describes a concrete customs,
    FTA, trade-remedy or export-control measure.  Final visibility is still
    decided by :func:`classify_report_layers`; this union never fabricates an
    official-document verification or a Samsung impact.
    """
    main = read_excel_safe(primary)
    if not main.empty:
        main = main.copy()
        main["SensingInputSource"] = primary.name
    fallback_path = fallback or NEWS_FALLBACK_FILE
    earlier = read_excel_safe(fallback_path)
    if not earlier.empty:
        earlier = earlier.loc[
            _official_news_fallback_mask(earlier)
            | _broad_material_policy_fallback_mask(earlier)
        ].copy()
        if not earlier.empty:
            earlier["SensingInputSource"] = fallback_path.name
            if "Content Type" not in earlier:
                earlier["Content Type"] = "News"
            for col in ("Headline", "Summary", "AI Analysis"):
                if col not in earlier:
                    earlier[col] = ""
            weak_summary = ~earlier.apply(
                lambda r: has_substantive_text(r.get("Summary"), r.get("Headline")), axis=1
            )
            earlier.loc[weak_summary, "Summary"] = earlier.loc[weak_summary, "Headline"].map(
                lambda title: f"공식기관 원문에서 '{s(title)}' 관세·통상 정책 신호가 확인되었습니다. 적용범위와 시행조건을 검증합니다."
            )
            weak_analysis = ~earlier.apply(
                lambda r: has_substantive_text(r.get("AI Analysis"), r.get("Headline")), axis=1
            )
            earlier.loc[weak_analysis, "AI Analysis"] = (
                "공식 정책 신호입니다. 삼성전자 영향은 대상 품목, HS, 법인과 거래경로가 확인된 후 별도로 판정합니다."
            )
            body_verified = earlier.get(
                "Body Verified", pd.Series("N", index=earlier.index)
            ).fillna("N").astype(str).str.upper().eq("Y")
            exact_document = earlier.apply(
                lambda r: any(_exact_official_document_url(r.get(col)) for col in (
                    "OfficialURL", "OfficialSourceURL", "URL"
                )), axis=1,
            )
            verified = body_verified & exact_document
            for col in ("OfficialURL", "OfficialSourceFlag", "OfficialSourceStatus", "OfficialDocumentVerified"):
                if col not in earlier:
                    earlier[col] = ""
                else:
                    earlier[col] = earlier[col].astype("object")
            earlier.loc[verified, "OfficialSourceFlag"] = "Y"
            earlier.loc[verified, "OfficialSourceStatus"] = "VERIFIED_EXACT"
            earlier.loc[verified, "OfficialDocumentVerified"] = "Y"
            earlier.loc[verified & earlier.get("OfficialURL", pd.Series("", index=earlier.index)).map(s).eq(""), "OfficialURL"] = earlier.loc[verified, "URL"]
    frames = [x for x in (main, earlier) if not x.empty]
    return pd.concat(frames, ignore_index=True, sort=False) if frames else pd.DataFrame()


def _broad_material_policy_fallback_mask(frame: pd.DataFrame) -> pd.Series:
    """Recover GTI-MAILLING recall without importing its visible noise.

    The row must name both a material customs/trade instrument and an
    operative public-policy action.  Commentary, market effects, corporate
    strategy, requests and anniversary explainers are rejected here and are
    checked again by the final gate.
    """
    if frame.empty:
        return pd.Series(False, index=frame.index, dtype=bool)
    text = pd.Series("", index=frame.index, dtype="object")
    for col in (
        "Headline", "Summary", "Direct Evidence", "Article Body Evidence",
        "Country", "Agency", "Source",
    ):
        if col in frame:
            text = text + " " + frame[col].fillna("").astype(str)
    material = text.str.contains(
        r"관세|통관|세관|품목분류|원산지|\bfta\b|자유무역협정|cbam|탄소국경|"
        r"반덤핑|덤핑방지|상계관세|세이프가드|무역구제|수출통제|전략물자|"
        r"tariff|customs|classification|rules?\s+of\s+origin|free\s+trade|"
        r"anti-?dumping|countervailing|safeguard|trade\s+remedy|export\s+control|dual[- ]use",
        case=False, regex=True, na=False,
    )
    operative = text.str.contains(
        r"시행|발효|개정|제정|공포|고시|부과|철폐|인상|인하|조사\s*개시|"
        r"예비판정|최종판정|서명|타결|채택|허가\s*요건|통제\s*목록|"
        r"effective|entered\s+into\s+force|amended|enacted|published|official\s+notice|"
        r"imposed|eliminated|tariff\s+(?:increase|cut)|investigation\s+initiated|"
        r"preliminary\s+determination|final\s+determination|signed|concluded|adopted|"
        r"licen[cs]e\s+requirement|control\s+list",
        case=False, regex=True, na=False,
    )
    noise = text.str.contains(
        r"주가|실적|매출|전망|칼럼|기고|사설|오피니언|환영|촉구|요청|"
        r"발효\s*\d+년|시행\s*\d+년|현지\s*생산\s*전략|업무협약|\bmou\b|"
        r"stock\s+price|earnings|outlook|opinion|welcomes?|urges?|requests?|"
        r"anniversary|local\s+production\s+strategy",
        case=False, regex=True, na=False,
    )
    return material & operative & ~noise


def direct_confirmed_mask(rows: pd.DataFrame) -> pd.Series:
    if rows.empty:
        return pd.Series(False, index=rows.index, dtype=bool)
    return rows.get("DirectConfirmedFlag", pd.Series("N", index=rows.index)).astype(str).str.upper().eq("Y")


def enrich_decision_status(rows: pd.DataFrame) -> pd.DataFrame:
    if rows.empty:
        return rows.copy()
    out = rows.copy()
    derived_verification = out.get("Body Verified", pd.Series("N", index=out.index)).astype(str).str.upper().eq("Y").map({True: "VERIFIED", False: "PENDING"})
    if "DecisionStatus" not in out: out["DecisionStatus"] = "Monitoring"
    else: out["DecisionStatus"] = out["DecisionStatus"].where(out["DecisionStatus"].fillna("").astype(str).str.strip().ne(""), "Monitoring")
    if "VerificationStatus" not in out: out["VerificationStatus"] = derived_verification
    else: out["VerificationStatus"] = out["VerificationStatus"].where(out["VerificationStatus"].fillna("").astype(str).str.strip().ne(""), derived_verification)
    if "PriorityEligible" not in out: out["PriorityEligible"] = "N"
    else: out["PriorityEligible"] = out["PriorityEligible"].fillna("N")
    news = out.get("Content Type", pd.Series("", index=out.index)).astype(str).str.lower().eq("news")
    direct = direct_confirmed_mask(out)
    proposed = out.get("Policy Stage", pd.Series("", index=out.index)).astype(str).str.upper().eq("PROPOSED_OR_MONITORING")
    verified = out["VerificationStatus"].eq("VERIFIED")
    score = pd.to_numeric(out.get("ExecutiveScore", 0), errors="coerce").fillna(0)
    priority_signal = out.get("ExecutiveTier", pd.Series("", index=out.index)).isin(["EXECUTIVE", "PRIORITY_WATCH"])
    out.loc[news & verified, "DecisionStatus"] = "Monitoring"
    out.loc[news & verified & proposed & priority_signal, "DecisionStatus"] = "Scenario Analysis"
    out.loc[news & verified & ~proposed & priority_signal & ~direct, "DecisionStatus"] = "Urgent Verification"
    out.loc[direct, "DecisionStatus"] = "Action Required"
    out.loc[news & verified & (direct | priority_signal) & score.ge(70), "PriorityEligible"] = "Y"
    return out


def select_priority(rows: pd.DataFrame, limit: int = 3) -> pd.DataFrame:
    if rows.empty:
        return rows.copy()
    eligible = rows[rows.get("PriorityEligible", pd.Series("N", index=rows.index)).astype(str).str.upper().eq("Y")].copy()
    rank = {"Action Required": 0, "Urgent Verification": 1, "Scenario Analysis": 2, "Monitoring": 3}
    eligible["_decision_rank"] = eligible.get("DecisionStatus", "Monitoring").map(rank).fillna(9)
    eligible = eligible.sort_values(["_decision_rank", "ExecutiveScore"], ascending=[True, False], kind="stable")
    return eligible.head(limit).drop(columns="_decision_rank")


def historical_keys(df: pd.DataFrame) -> set[str]:
    keys: set[str] = set()
    for _, r in df.iterrows():
        url = s(r.get("URL")).lower()
        headline = re.sub(r"\W+", "", s(r.get("Headline")).lower())
        if url: keys.add("U:" + url)
        if headline: keys.add("H:" + headline)
    return keys


def remove_history(rows: pd.DataFrame, old: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    if rows.empty or old.empty:
        return rows.copy(), 0
    known = historical_keys(old)
    mask = []
    for _, r in rows.iterrows():
        url = s(r.get("URL")).lower()
        headline = re.sub(r"\W+", "", s(r.get("Headline")).lower())
        # A valid official URL is the document identity.  Headline fallback is
        # used only when URL is absent, because separate bills can share the
        # exact same title (for example multiple 관세법 일부개정법률안).
        mask.append(("U:" + url in known) if url else (bool(headline) and "H:" + headline in known))
    dup = pd.Series(mask, index=rows.index)
    return rows[~dup].copy(), int(dup.sum())


def executive_sentence(rows: pd.DataFrame) -> str:
    if rows.empty:
        return "최근 24시간 내 새로 확인된 삼성전자 관세·통상 핵심 조치는 없습니다. 기존 고위험 정책은 변동 여부를 계속 모니터링합니다."
    axes = []
    priority = select_priority(rows, 3)
    source = priority if not priority.empty else rows.head(3)
    for _, r in source.iterrows():
        fam = s(r.get("PolicyFamily"))
        if fam == "SEMICONDUCTOR_TARIFF": axes.append("미국 반도체 관세와 현지생산 조건")
        elif fam == "CUSTOMS_PROCEDURE": axes.append("베트남 통관절차 변경")
        elif fam == "ORIGIN_TRANSshipment": axes.append("원산지·우회수출 검증")
        elif fam == "TARIFF": axes.append("주요국 관세협상 후속조건")
    axes = list(dict.fromkeys(axes))
    joined = "·".join(axes) if axes else "관세·통상 정책 변화"
    return f"금일 핵심 센싱은 {joined}입니다. HQ Customs는 시행조건과 대상 품목·법인·거래경로를 확인하고, 확정 전 사안은 비용 시나리오와 증빙 준비 수준으로 관리해야 합니다."


def action_text(row: pd.Series) -> str:
    fam = s(row.get("PolicyFamily"))
    if fam == "SEMICONDUCTOR_TARIFF":
        return "대미 반도체 품목별 관세 Cost와 미국 생산 전환 손익을 시나리오별 산출하고 발표·시행 Trigger를 지정"
    if fam == "CUSTOMS_PROCEDURE":
        return "베트남 법인과 Circular 원문·적용 국경·시행일을 확인하고 통관 SOP 및 시스템 변경사항을 Gap 분석"
    if fam == "ORIGIN_TRANSshipment":
        return "베트남 생산품의 BOM·원산지·제조공정·선적경로를 연결한 Origin Traceability 증빙 점검"
    return s(row.get("Action Plan")) or "원문·적용범위·시행일을 확인하고 관련 법인 영향도를 재판정"


def esc(v) -> str:
    return html.escape(s(v))


def build_html(rows: pd.DataFrame, run_date: str) -> str:
    priority = select_priority(rows, 3)
    direct_n = int(direct_confirmed_mask(rows).sum())
    urgent_n = int(rows.get("DecisionStatus", pd.Series(dtype=str)).eq("Urgent Verification").sum())
    scenario_n = int(rows.get("DecisionStatus", pd.Series(dtype=str)).eq("Scenario Analysis").sum())
    monitoring_n = int(rows.get("DecisionStatus", pd.Series(dtype=str)).eq("Monitoring").sum())
    pending_n = int(rows.get("DecisionStatus", pd.Series(dtype=str)).eq("Verification Pending").sum())
    cards = []
    for i, (_, r) in enumerate(priority.iterrows(), 1):
        badge = esc(r.get("DecisionStatus"))
        cards.append(f"""
        <div class='card'><div class='badge'>{badge}</div>
        <h3>{i}. {esc(r.get('Headline'))}</h3>
        <p><b>임원 판단</b> {esc(r.get('ContractReason'))}</p>
        <p><b>삼성전자 관세업무</b> {esc(r.get('AI Analysis')) or '직접 비용은 미확정이며 적용범위 검증이 필요합니다.'}</p>
        <p><b>지시사항</b> {esc(action_text(r))}</p>
        <p class='meta'><b>원본 게시일자</b> {esc(row_publication_date(r))} · {esc(r.get('Country'))} · {esc(r.get('Agency') or r.get('Source'))} · <a href='{esc(r.get('URL'))}'>원문</a></p></div>""")
    if not cards:
        cards.append("<div class='empty'><b>신규 Action Queue 없음</b><br>Direct 확정 또는 원문 검증을 통과한 우선 검토대상이 없습니다.</div>")

    def table_rows(frame: pd.DataFrame) -> str:
        rendered = []
        for _, r in frame.iterrows():
            original_date = row_publication_date(r)
            rendered.append(f"<tr><td>{esc(r.get('DecisionStatus'))}</td><td>{esc(original_date)}</td><td><a href='{esc(r.get('URL'))}'>{esc(r.get('Headline'))}</a></td><td>{esc(r.get('Country'))}</td><td>{esc(r.get('ContractReason'))}</td></tr>")
        return "".join(rendered)

    verified = rows[rows.get("VerificationStatus", pd.Series("PENDING", index=rows.index)).eq("VERIFIED")]
    pending = rows[rows.get("VerificationStatus", pd.Series("PENDING", index=rows.index)).ne("VERIFIED")]
    return f"""<!doctype html><html><head><meta charset='utf-8'><style>
    body{{font-family:'SamsungOne-400','SamsungOne',Arial,'Malgun Gothic',sans-serif;color:#172033;max-width:980px;margin:auto;padding:24px;background:#f5f7fb}}
    header,.section{{background:white;border-radius:12px;padding:22px;margin-bottom:14px}} h1{{margin:0;color:#123b70;font-size:16pt}} h2{{color:#123b70;font-size:14pt}}
    .lead{{font-size:17px;line-height:1.65;border-left:5px solid #1d63b7;padding:12px 16px;background:#eef5ff}}
    .metric{{display:inline-block;margin-right:18px;font-weight:bold}} .card{{border:1px solid #dbe4ef;border-radius:10px;padding:16px;margin:12px 0}}
    .badge{{display:inline-block;background:#e8f1ff;color:#174f91;border-radius:10px;padding:4px 9px;font-size:12px}} .meta{{font-size:12px;color:#687386}}
    .pending{{border-left:5px solid #d79b00}} .verified{{border-left:5px solid #2b8a3e}}
    table{{width:100%;border-collapse:collapse}} th,td{{padding:9px;border-bottom:1px solid #e4e8ef;text-align:left;font-size:13px}} .empty{{padding:18px;background:#f7f8fa}}
    </style></head><body><header><h1>[GTI Radar] Global Trade Intelligence</h1><p>{run_date} | Samsung Electronics Customs Executive Brief</p></header>
    <section class='section'><h2>1. 오늘의 관세정책 센싱</h2><p class='lead'><b>{esc(executive_sentence(rows))}</b></p>
    <span class='metric'>보고 {len(rows)}건</span><span class='metric'>Action Required {direct_n}건</span><span class='metric'>Urgent Verification {urgent_n}건</span><span class='metric'>Scenario {scenario_n}건</span><span class='metric'>Monitoring {monitoring_n}건</span><span class='metric'>Verification Pending {pending_n}건</span></section>
    <section class='section'><h2>2. Samsung Customs Action Queue</h2>{''.join(cards)}</section>
    <section class='section verified'><h2>3. 원문 검증 완료 ({len(verified)}건)</h2><table><tr><th>상태</th><th>원본 게시일자</th><th>정책 신호</th><th>국가</th><th>선정 근거</th></tr>{table_rows(verified)}</table></section>
    <section class='section pending'><h2>4. 원문 확인 필요 ({len(pending)}건)</h2><table><tr><th>상태</th><th>원본 게시일자</th><th>정책 신호</th><th>국가</th><th>확인 사유</th></tr>{table_rows(pending)}</table></section>
    <section class='section'><small>정책 존재는 기사 원문·공식출처로만 판정하며 AI 분석문은 증거로 사용하지 않습니다. Contract {CONTRACT_VERSION}</small></section></body></html>"""


def write_xlsx(path: Path, rows: pd.DataFrame) -> None:
    top3 = select_priority(rows, 3)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        rows.to_excel(writer, sheet_name="Executive Radar", index=False)
        top3.to_excel(writer, sheet_name="Priority Watch Top3", index=False)
        if rows.empty:
            pd.DataFrame({"Message": ["금일 신규 핵심정책 없음"]}).to_excel(writer, sheet_name="Run Summary", index=False)
        else:
            pd.DataFrame({"Metric": ["Selected", "Action Required", "Urgent Verification", "Scenario Analysis", "Monitoring", "Verification Pending", "Contract"], "Value": [len(rows), int(direct_confirmed_mask(rows).sum()), int(rows["DecisionStatus"].eq("Urgent Verification").sum()), int(rows["DecisionStatus"].eq("Scenario Analysis").sum()), int(rows["DecisionStatus"].eq("Monitoring").sum()), int(rows["DecisionStatus"].eq("Verification Pending").sum()), CONTRACT_VERSION]}).to_excel(writer, sheet_name="Run Summary", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 24
            for cell in ws[1]:
                cell.font = __import__("openpyxl").styles.Font(bold=True, color="FFFFFF")
                cell.fill = __import__("openpyxl").styles.PatternFill("solid", fgColor="1F4E78")
            for col in ws.columns:
                letter = col[0].column_letter
                ws.column_dimensions[letter].width = min(55, max(12, max(len(s(c.value)) for c in col) + 2))


# ---------------------------------------------------------------------------
# v50 fixed-form executive report contract
# ---------------------------------------------------------------------------
ENGINE_VERSION = "v53.3 DUAL-SOURCE POLICY UNION AND EVENT-INTEGRITY LOCK"
HEALTH_FILE = BASE / "1.site_crawl_health.xlsx"


def yn(df: pd.DataFrame, col: str) -> pd.Series:
    return df.get(col, pd.Series("N", index=df.index)).fillna("N").astype(str).str.upper().eq("Y")


def text_blob(df: pd.DataFrame) -> pd.Series:
    cols = [c for c in ["Headline", "Summary", "AI Analysis", "Issue", "Country", "Agency", "Source"] if c in df]
    if not cols:
        return pd.Series("", index=df.index)
    out = pd.Series("", index=df.index)
    for col in cols:
        out = out + " " + df[col].fillna("").astype(str)
    return out.str.lower()


def _row_native_text(row: pd.Series) -> str:
    """Article-native text only; AI Summary/Analysis must not create relevance."""
    body = s(row.get("Article Body Evidence"))
    # Remove recommendation/navigation tails. They frequently contain an
    # unrelated Samsung headline and previously manufactured Watch relevance.
    body = re.split(
        r"많이\s*본\s*뉴스|인기\s*기사|추천\s*기사|"
        r"related\s+(?:news|articles)|most\s+read|copyright\s*©",
        body, maxsplit=1, flags=re.I,
    )[0]
    return " ".join([
        s(row.get("Headline")), body, s(row.get("Country")),
        s(row.get("Agency")), s(row.get("Source")),
    ]).lower()


def _canonical_policy_family(row: pd.Series) -> str:
    """Stable event identity across publishers and Korean/English headlines."""
    t = _row_native_text(row)
    decision_text = " ".join([
        s(row.get("Headline")), s(row.get("Direct Evidence")),
    ]).lower()
    # Country + measure + product identities observed across the two source
    # pipelines.  These rules precede upstream EventKey because a legacy AI
    # key can contain a wrong country, company or product.
    if re.search(r"영국|\buk\b|united kingdom", t, re.I) and re.search(
        r"후판|heavy\s+plate|thick\s+steel\s+plate", t, re.I,
    ) and re.search(r"반덤핑|덤핑방지|anti-?dumping", t, re.I):
        return "GB|TRADE_REMEDY|ANTI_DUMPING|HEAVY_PLATE"
    if re.search(r"eu|유럽연합|european union", t, re.I) and re.search(
        r"이중용도|dual[- ]use", t, re.I,
    ) and re.search(
        r"수출통제|통제\s*목록|허가\s*요건|export\s+control|control\s+list|licen[cs]e",
        t, re.I,
    ):
        return "EU|EXPORT_CONTROL|DUAL_USE|CONTROL_LIST"
    if re.search(r"미국|u\.s\.|united states|\bbis\b|산업보안국", t, re.I) and re.search(
        r"수출통제|수출\s*허가|export\s+control|export\s+licen[cs]e|허가\s*요건", t, re.I,
    ) and re.search(
        r"반도체|칩|첨단\s*컴퓨팅|ai\s*서버|semiconductor|chip|advanced\s+computing|ai\s+server",
        t, re.I,
    ):
        return "US|EXPORT_CONTROL|BIS|ADVANCED_COMPUTING_SEMICONDUCTOR"
    if re.search(r"eu|유럽연합", t, re.I) and re.search(
        r"냉연(?:강판|평판강)|cold.?rolled(?: flat)? steel", t, re.I,
    ) and re.search(r"반덤핑|anti-?dumping", t, re.I):
        return "EU_COLD_ROLLED_FLAT_STEEL_ANTIDUMPING_2026"
    if re.search(r"한.?eu|korea.{0,10}eu", t, re.I) and re.search(
        r"fta.{0,20}상품무역위원회|상품무역위원회|trade\s+committee", t, re.I,
    ) and re.search(r"산업가속화법|cbam|ppwr|규제협력|역내산", t, re.I):
        return "KR_EU_FTA_TRADE_COMMITTEE_REQUESTS_2026"
    if re.search(r"베트남|vietnam", t, re.I) and re.search(
        r"efta|유럽자유무역연합|노르웨이|스위스", t, re.I,
    ) and re.search(r"fta|자유무역협정|free.?trade", t, re.I):
        return "VN_EFTA_FTA_SIGNED_2026"
    if re.search(r"중국|china|chinese", t, re.I) and re.search(
        r"(?:40개|40\s+technolog).{0,35}(?:수출통제|수출\s*(?:금지|제한)|export)", t, re.I,
    ):
        return "CN_EXPORT_RESTRICTED_TECH_LIST_CONSULTATION_2026"
    if re.search(r"러시아|russia", t, re.I) and re.search(
        r"제재|sanction", t, re.I,
    ) and re.search(r"관세|tariff|행정명령|executive order", t, re.I):
        return "US_RUSSIA_SANCTIONS_TARIFF_ORDER_2026"
    # Cross-publisher identities observed in production.  These rules must run
    # before trusting STEP4 EventKey because legacy/misclassified keys can name
    # an entirely different event (for example a Taiwan control as a US tariff).
    if re.search(r"중국|china|chinese", t, re.I) and re.search(
        r"수출\s*(?:금지|제한)\s*기술\s*목록|export.{0,25}(?:prohibited|restricted).{0,20}technolog|"
        r"수출통제.{0,30}(?:ai|인공지능).{0,30}(?:바이오|태양광)", t, re.I,
    ) and re.search(r"의견\s*수렴|개정(?:안)?|consultation|revision|draft", t, re.I):
        return "CN_EXPORT_RESTRICTED_TECH_LIST_CONSULTATION_2026"
    if re.search(r"미국|u\.s\.|united states|bis|산업보안국|미\s*상무부", t, re.I) and re.search(
        r"ai.{0,20}(?:반도체|칩|서버|연산)|(?:반도체|칩|서버).{0,20}ai|"
        r"advanced.{0,20}(?:chip|semiconductor)|computing\s+(?:power|capacity)", t, re.I
    ) and re.search(r"수출통제|수출.{0,15}허가|export control|export.{0,15}licen[cs]e|허가\s*요건", t, re.I):
        return "US_BIS_AI_COMPUTE_EXPORT_CONTROL_2026"
    if re.search(r"대만|taiwan", t, re.I) and re.search(
        r"ai\s*(?:반도체|칩|서버)|첨단\s*반도체|ai\s*(?:chip|server)|advanced\s*semiconductor",
        t, re.I,
    ) and re.search(r"중국|china", t, re.I) and re.search(
        r"수출통제|수출\s*(?:제한|금지)|export\s*control|export\s*restriction", t, re.I,
    ):
        return "TW_AI_SEMICON_SERVER_CN_EXPORT_CONTROL_2026"
    # The same Korean decree is routinely published with a procedural title
    # (Cabinet approval) and a substantive title (security/data restrictions).
    # Both belong to one policy event.
    if re.search(r"대외무역법\s*시행령|foreign trade act.{0,20}(?:decree|enforcement)", t, re.I) and re.search(
        r"국무회의|경제안보|국가안보|정보\s*유출|정보\s*보호|수출입\s*제한|"
        r"cabinet|economic security|national security|information protection|trade restriction",
        t, re.I,
    ):
        return "KR_FOREIGN_TRADE_ACT_SECURITY_RESTRICTION_2026"
    if re.search(r"cbam|탄소국경조정", t, re.I) and re.search(
        r"미국|ustr|u\.s\.|united states", t, re.I
    ) and re.search(r"무역장벽|대응\s*조치|의견\s*수렴|trade barrier|response|comments", t, re.I):
        return "US_EU_CBAM_TRADE_BARRIER_REVIEW_2026"
    if re.search(r"대외무역법|foreign trade act", t, re.I) and re.search(
        r"국가안보|정보보호|national security|information protection", t, re.I
    ) and re.search(r"수출입\s*제한|import.*export.*restrict|trade restriction", t, re.I):
        return "KR_FOREIGN_TRADE_ACT_SECURITY_RESTRICTION_2026"
    if re.search(r"관세청|korea customs service", t, re.I) and re.search(
        r"인도|india", t, re.I
    ) and re.search(r"이집트|egypt", t, re.I) and re.search(r"연수|교육|training", t, re.I):
        return "KR_KCS_INDIA_EGYPT_TRAINING_2026"
    if re.search(r"fedex|페덱스", t, re.I) and re.search(
        r"import tool|수입\s*통관|관부가세.*결제", t, re.I
    ):
        return "FEDEX_IMPORT_TOOL_KR_2026"
    if re.search(r"미국|u\.s\.|united states|bis|산업보안국|상무부", t, re.I) and re.search(
        r"ai.{0,20}(?:반도체|칩|서버|연산)|(?:반도체|칩|서버).{0,20}ai|"
        r"advanced.{0,20}(?:chip|semiconductor)|computing\s+(?:power|capacity)", t, re.I
    ) and re.search(r"수출통제|수출.{0,15}허가|export control|export.{0,15}licen[cs]e|허가\s*요건", t, re.I):
        return "US_BIS_AI_COMPUTE_EXPORT_CONTROL_2026"
    if re.search(r"전략물자|strategic item|export control", t, re.I) and re.search(
        r"불법\s*수출|우회\s*수출|illegal export|circumvention", t, re.I
    ) and re.search(r"ai\s*서버|server|반도체|semiconductor|134배", t, re.I):
        return "KR_ELECTRONICS_STRATEGIC_EXPORT_ENFORCEMENT_2026"
    if re.search(r"외국환거래규정|foreign exchange transaction regulation", t, re.I) and re.search(
        r"개정|행정예고|amend|notice", t, re.I
    ):
        return "KR_FOREIGN_EXCHANGE_REGULATION_AMENDMENT_2026"
    if re.search(r"코트라|kotra", t, re.I) and re.search(r"관세\s*환급|tariff\s*refund", t, re.I) and re.search(r"5244|5천\s*200|5200|50여\s*개사|48개사|50개사", t, re.I):
        return "KR_KOTRA_US_TARIFF_REFUND_2026"
    if "cptpp" in t and re.search(r"가입|보류|제동|무산|지연|bid|membership", t, re.I):
        return "KR_CPTPP_MEMBERSHIP_DELAY_2026"
    if re.search(r"중국|china|chinese", t, re.I) and re.search(r"eu|유럽연합", t, re.I) and re.search(r"하이브리드|hybrid", t, re.I) and re.search(r"수출\s*(?:제한|축소|조절)|limit.*export|halve.*import", t, re.I):
        return "CN_EU_HYBRID_EXPORT_LIMIT_2026"
    if re.search(r"러시아|russia", t, re.I) and re.search(r"경유|diesel", t, re.I) and re.search(r"트럼프|trump|미국|u\.s\.", t, re.I):
        return "US_RUSSIA_DIESEL_DEAL_2026"
    if re.search(r"lg전자|엘지전자|lg electronics", decision_text, re.I) and re.search(r"인도|india", decision_text, re.I) and re.search(r"로열티|royalt", decision_text, re.I) and re.search(r"관세|customs|duty|과세", decision_text, re.I):
        return "IN_LG_ELECTRONICS_ROYALTY_CUSTOMS_ASSESSMENT"
    if re.search(r"삼성전자|samsung electronics", decision_text, re.I) and re.search(r"인도|india", decision_text, re.I) and re.search(r"oled|디스플레이", decision_text, re.I) and re.search(r"관세|customs|duty|추징|조사", decision_text, re.I):
        return "IN_SAMSUNG_OLED_CUSTOMS_CASE"
    if re.search(r"필리핀|philippines", t, re.I) and re.search(r"eu|유럽연합", t, re.I) and re.search(r"fta|자유무역협정", t, re.I):
        return "EU_PHILIPPINES_FTA_NEGOTIATION_2026"
    if re.search(r"eu\s*customs\s*reform|eu\s*관세\s*개혁|통합\s*관세\s*코드|union\s*customs\s*code", t, re.I):
        return "EU_CUSTOMS_REFORM_EFFECTIVE_2026"
    if re.search(r"변압기|transformer", t, re.I) and re.search(r"철심|코어|core", t, re.I) and re.search(r"세이프가드|safeguard", t, re.I):
        return "EU_TRANSFORMER_CORE_SAFEGUARD_2026"
    if re.search(r"신고\s*포상금", t) and re.search(r"상한|내부\s*신고|누진형", t):
        return "KR_CUSTOMS_REPORTING_REWARD_REFORM_2026"
    if "cptpp" in t and re.search(r"제주|농어민|농수산", t):
        return "KR_CPTPP_JEJU_AGRI_OPPOSITION_2026"
    if "이차전지" in t and re.search(r"우회\s*수출|불법\s*수출|4800억|4천800억", t):
        return "KR_BATTERY_TRANSSHIPMENT_ENFORCEMENT_2026"
    if re.search(r"미국|u\.s\.|united states|bis|산업보안국", t, re.I) and re.search(
        r"ai\s*(?:반도체|칩|서버)|advanced\s+(?:ai\s+)?(?:chip|semiconductor)|computing\s+power", t, re.I
    ) and re.search(r"수출통제|수출\s*허가|export control|export licen[cs]e|허가\s*요건", t, re.I):
        return "US_BIS_AI_COMPUTE_EXPORT_CONTROL_2026"
    if re.search(r"eu|유럽연합", t, re.I) and re.search(r"영국|uk|united kingdom", t, re.I) and re.search(
        r"배터리|battery", t, re.I
    ) and re.search(r"원산지|rules?\s+of\s+origin", t, re.I):
        return "EU_UK_BATTERY_RULES_OF_ORIGIN_2027"
    if re.search(r"인도|india", t, re.I) and re.search(r"eu|유럽연합", t, re.I) and re.search(
        r"fta|free trade agreement|자유무역협정", t, re.I
    ):
        return "IN_EU_FTA_SIGNING_2026"
    if re.search(r"한[·\s-]*중|중[·\s-]*한|korea.{0,10}china|china.{0,10}korea", t, re.I) and re.search(
        r"fta|자유무역협정", t, re.I
    ) and re.search(r"2단계|후속협상|서비스.{0,10}투자|service.{0,10}investment", t, re.I):
        return "KR_CN_FTA_SERVICE_INVESTMENT_CONCLUSION_2026"
    rules = [
        ("US_RUSSIA_IRAN_SECONDARY_TARIFF_100", [
            ["러시아", "russia"], ["이란", "iran", "원유", "oil", "natural gas"],
            ["100%", "100％", "secondary tariff", "제재법", "sanctions act"],
        ]),
        ("KR_US_INVESTMENT_301_232_COST", [
            ["대미투자", "미국 투자", "u.s. investment", "us investment"],
            ["301조", "section 301", "232조", "section 232", "관세"],
            ["중간재", "자본재", "설비", "equipment", "capital goods"],
        ]),
        ("US_CHINA_SUMMIT_TARIFF_NEGOTIATION", [
            ["트럼프", "미국", "u.s."], ["시진핑", "중국", "china"],
            ["정상회담", "회담", "summit", "관세 담판", "tariff negotiation"],
        ]),
        ("US_SEMICON_TARIFF_INVESTMENT_PRESSURE", [
            ["반도체", "semiconductor", "chip"], ["100%", "100％", "관세", "tariff"],
            ["미국 투자", "현지 생산", "local production", "invest"],
        ]),
        ("VN_STRATEGIC_EXPORT_CONTROL", [
            ["베트남", "vietnam"], ["수출통제", "전략물자", "export control"],
            ["hs코드", "hs code", "기술사양", "재수출", "환적", "re-export", "transshipment"],
        ]),
    ]
    for key, groups in rules:
        if all(any(term in t for term in group) for group in groups):
            return key
    existing = s(row.get("EventKey")) or s(row.get("Cluster"))
    if existing and not existing.upper().startswith("AUTO_") and _existing_event_key_consistent(existing, t):
        return existing.casefold()
    title = re.sub(r"[^0-9a-z가-힣%]+", " ", s(row.get("Headline")).lower())
    return "title:" + " ".join(title.split()[:14])


def _existing_event_key_consistent(existing: str, native_text: str) -> bool:
    """Reject a stale upstream identity when its named entities are absent.

    STEP4 historically attached a Samsung/OLED customs key to an unrelated
    lithium-mining article.  Existing keys remain useful for generic events,
    but any specific entity/product encoded in the key must also occur in the
    article-native text.
    """
    key = existing.casefold()
    text = native_text.casefold()
    anchors = {
        "samsung": r"samsung|삼성",
        "lg": r"(?:^|_)lg(?:_|$)|lg전자|엘지전자|lg electronics",
        "oled": r"oled|유기발광",
        "semicon": r"semiconductor|반도체|chip|칩",
        "battery": r"battery|배터리|이차전지",
        "cptpp": r"cptpp",
        "cbam": r"cbam|탄소국경조정",
        "steel": r"steel|철강|강판",
        "louisiana": r"louisiana|루이지애나",
    }
    # Country/entity-bearing upstream keys are accepted only when the same
    # identity occurs in article-native text.  This blocks legacy keys such as
    # US_KR_STEEL_LOUISIANA from collapsing an unrelated EU anti-dumping event.
    if re.search(r"(?:^|_)us(?:_|$)", key) and not re.search(
        r"미국|u\.s\.|united states|ustr|us customs", text, re.I,
    ):
        return False
    if re.search(r"(?:^|_)kr(?:_|$)", key) and not re.search(
        r"한국|korea|korean", text, re.I,
    ):
        return False
    required = [pattern for token, pattern in anchors.items() if token in key]
    return all(re.search(pattern, text, re.I) for pattern in required)


def _context_noise(row: pd.Series) -> bool:
    """Remove non-policy/background noise from the visible report, not Excel audit."""
    t = _row_native_text(row)
    title = s(row.get("Headline")).lower()
    samsung_named = bool(re.search(
        r"삼성전자|삼성sdi|samsung electronics|samsung semiconductor|samsung sdi", t, re.I
    ))
    current_measure = bool(re.search(
        r"시행|발효|부과|인상|인하|철회|폐지|개정|조사\s*개시|예비판정|최종판정|"
        r"입법예고|행정예고|고시|공고|명령|지정|금지|강화|완화|"
        r"effective|entered into force|imposed|amended|investigation initiated|"
        r"preliminary determination|final determination|official notice|executive order",
        t, re.I,
    ))
    hard_noise = bool(re.search(
        r"합성니코틴|유사니코틴|마운자로|위고비|농축산물|농가경제|일본\s*농업|"
        r"쌀|사과|유전자\s*변형\s*감자|고용보험|워크셰어링|benefit-processing|"
        r"service canada|현대차|자동차\s*문제|car\s+problem|jewelers|보석|다이아몬드",
        title, re.I,
    ))
    executive_or_generic_ai = bool(re.search(
        r"임원\s*(?:조기\s*)?인사|사장단\s*인사|리더십\s*개편|사업부장\s*겸직|"
        r"ai\s*(?:세이프가드|답변\s*오류|안전|에이전트)", title, re.I,
    ))
    agriculture_enforcement = bool(re.search(
        r"농식품|농축산물|농수산물|포도|소고기|돼지|과일|두리안|원산지\s*위반", t, re.I,
    )) and not samsung_named
    old_policy_rehash = bool(re.search(
        r"202[0-5]년.{0,30}(?:시행|발효|부과|개정)|과거.{0,30}(?:정책|관세|규제)|"
        r"historical|since\s+202[0-5]|in\s+202[0-5]", t, re.I,
    )) and bool(re.search(r"과거|재해석|회고|역사|rehash|historical", title, re.I)) \
       and not bool(re.search(r"2026년?.{0,40}(?:시행|발효|부과|개정|조사\s*개시|판정)", t, re.I))
    opinion_or_history = bool(re.search(
        r"paul krugman|why does everyone hate|\[칼럼|\[기고|\[사설|\[데스크의\s*창\]|오피니언|"
        r"시각과\s*전망|cptpp.{0,30}무조건\s*가야|관영매체|"
        r"보호무역주의\s*안돼|촉구|주장|"
        r"1980년대|1990년대|역사적\s*배경|historical background",
        title, re.I,
    ))
    anniversary_or_usage_review = bool(re.search(
        r"발효\s*\d+년|시행\s*\d+년|활용\s*과제|활용률.{0,20}(?:과제|제고)|"
        r"\d+\s*years?\s+since|anniversary|utili[sz]ation.{0,30}challenge",
        title, re.I,
    )) and not bool(re.search(
        r"개정|추가\s*의정서|신규\s*합의|재협상\s*타결|관세\s*(?:인하|철폐)|"
        r"amended|new agreement|additional protocol|tariff (?:cut|elimination)",
        title, re.I,
    ))
    local_support_mou = bool(re.search(
        r"(?:지역|중소).{0,30}(?:기업|산업).{0,30}(?:수출\s*경쟁력|해외시장).{0,20}(?:지원|강화)|"
        r"업무협약|\bmou\b|애로사항\s*(?:발굴|해소)|관세행정\s*지원",
        title, re.I,
    )) and not bool(re.search(
        r"법령|법률|규정|고시|공고|관보|행정예고|입법예고|개정|시행|부과|판정|"
        r"law|regulation|official notice|gazette|amend|effective|imposed|determination",
        title, re.I,
    ))
    unrelated_enforcement = bool(re.search(
        r"k-?뷰티|화장품|명품|농식품|농축산물|농수산물", t, re.I
    )) and bool(re.search(r"짝퉁|위조상품|단속|적발|원산지", t, re.I))
    employment_support = "tariff support" in t and not current_measure
    non_policy_story = bool(re.search(
        r"결혼|부고|무역흑자|무역적자|수출\s*급증|수출\s*물류|인터뷰|국감장|"
        r"현장조사\s*거부|incoming passengers|duty-not-paid cigarettes|여행객|담배",
        title, re.I,
    ))
    company_strategy_story = bool(re.search(
        r"현지\s*생산\s*(?:승부수|전략)|공장\s*\d+개|생산기지|전초기지|"
        r"builds?\s+\d+\s+plants?|local\s+production\s+strategy|sidestepping\s+tariffs",
        title, re.I,
    )) and not bool(re.search(
        r"정부|당국|위원회|법원|관보|고시|공고|행정명령|법안|"
        r"government|commission|authority|court|official notice|executive order|regulation",
        title, re.I,
    ))
    broad_commentary = bool(re.search(
        r"자유무역의\s*종말|각자도생|생존\s*전략|세계경제.{0,20}(?:흔든|전망)|"
        r"end\s+of\s+free\s+trade|global\s+economic\s+outlook",
        title, re.I,
    ))
    market_effect_story = bool(re.search(
        r"가격.{0,20}(?:최고|급등|상승)|값.{0,20}(?:최고|급등|상승)|"
        r"공급\s*부족|매출|실적|주가|price.{0,20}(?:high|rise|surge)|supply shortage",
        title, re.I,
    )) and not bool(re.search(
        r"신규\s*부과|관세\s*(?:인상|인하|철회|폐지)|조사\s*개시|예비판정|최종판정|"
        r"new\s+tariff|tariff\s+(?:increase|cut|withdrawal)|investigation initiated|final determination",
        title, re.I,
    ))
    customs_training = bool(re.search(
        r"(?:관세청|세관|customs).{0,50}(?:연수|교육|전수|training)|"
        r"(?:연수|교육|전수|training).{0,50}(?:관세청|세관|customs)", t, re.I,
    )) and not samsung_named
    private_service = bool(re.search(r"fedex|페덱스", t, re.I)) and bool(re.search(
        r"플랫폼|서비스|import tool|통합\s*결제|온라인\s*결제", t, re.I,
    )) and not samsung_named
    unrelated_company_case = bool(re.search(
        r"오스템|임플란트|치과용|osstem|implant", t, re.I,
    )) and bool(re.search(
        r"소송|판결|환급|추징|관세|litigation|judgment|refund|customs", t, re.I,
    )) and not samsung_named
    virtual_asset_policy = bool(re.search(
        r"가상자산|암호화폐|코인거래소|crypto(?:currency)?|virtual asset", t, re.I,
    )) and not samsung_named
    unrelated_textile_trade_remedy = bool(re.search(
        r"폴리에스터\s*원사|섬유|방적사|polyester\s*yarn|textile", t, re.I,
    )) and not bool(re.search(
        r"반도체|디스플레이|배터리|전자제품|삼성|semiconductor|display|battery|electronics",
        t, re.I,
    ))
    negotiation_only = bool(re.search(
        r"협상|negotiation|talks", title, re.I,
    )) and not bool(re.search(
        r"타결|서명|발효|공식\s*합의|concluded|signed|entered into force", title, re.I,
    ))
    implementation_check_only = bool(re.search(
        r"이행\s*(?:상황\s*)?점검|상황\s*점검|implementation\s+review", title, re.I,
    )) and not bool(re.search(r"고시|개정|시행|제정|부과|금지|official notice|amended|effective", title, re.I))
    absolute_noise = (
        executive_or_generic_ai or agriculture_enforcement or unrelated_enforcement
        or customs_training or private_service or unrelated_company_case
        or virtual_asset_policy or unrelated_textile_trade_remedy
    )
    conditional_noise = (
        hard_noise or old_policy_rehash or opinion_or_history or anniversary_or_usage_review or employment_support
        or non_policy_story or company_strategy_story or broad_commentary
        or market_effect_story or negotiation_only or implementation_check_only
        or local_support_mou
    ) and not samsung_named
    return absolute_noise or conditional_noise


def _non_policy_context_case(row: pd.Series) -> bool:
    """Fail closed for items that describe relevance but no new public policy.

    STEP4 AI may mark these rows as a policy event.  The final report therefore
    re-checks article-native evidence and ignores the AI flag for four common
    false-positive classes: historical explainers, private-sector intentions,
    one-company certifications and requests without a counterpart decision.
    """
    headline = s(row.get("Headline"))
    body = s(row.get("Article Body Evidence"))[:7000]
    t = f"{headline} {body}"

    published = pd.to_datetime(
        row.get("Publish Date", row.get("Date", row.get("Original Publish Date"))),
        errors="coerce",
    )
    report_year = int(published.year) if not pd.isna(published) else datetime.now().year
    headline_years = [int(y) for y in re.findall(r"\b(20\d{2})\b", headline)]
    historical_headline = any(y <= report_year - 1 for y in headline_years) and not bool(re.search(
        rf"{report_year}.{{0,35}}(?:시행|발효|부과|판정|고시|명령|결정)|"
        rf"(?:effective|imposed|determination|order).{{0,35}}{report_year}",
        t, re.I,
    ))

    private_intention = bool(re.search(
        r"업계.{0,45}(?:검토|활용|신청|추진)|기업.{0,45}(?:검토|요청)|"
        r"활용\s*가닥|조사\s*신청\s*검토|자료\s*확보\s*후\s*조사\s*신청|"
        r"industry.{0,45}(?:consider|plan|petition|request)",
        t, re.I,
    )) and not bool(re.search(
        r"정부.{0,30}(?:조사\s*개시|최종판정|예비판정|부과|시행)|"
        r"당국.{0,30}(?:조사\s*개시|최종판정|예비판정|부과|시행)|"
        r"authority.{0,30}(?:initiated|determination|imposed|effective)",
        headline, re.I,
    ))

    company_certification = bool(re.search(
        r"(?:기업|회사|포스코|현대|lg|삼성|sk|company).{0,50}aeo.{0,30}(?:취득|인증|등급)|"
        r"aeo.{0,30}(?:취득|인증|등급).{0,50}(?:기업|회사|포스코|현대|lg|삼성|sk|company)",
        t, re.I,
    )) and not bool(re.search(
        r"aeo.{0,35}(?:제도|규정|기준).{0,25}(?:개정|시행|변경)|"
        r"(?:개정|시행|변경).{0,35}aeo", headline, re.I,
    ))

    request_without_decision = bool(re.search(
        r"(?:정부|한국|우리\s*측|산업통상).{0,70}(?:요청|요구|촉구|협조)|"
        r"(?:요청|요구|촉구|협조).{0,70}(?:eu|유럽연합|상대국)",
        t, re.I,
    )) and not bool(re.search(
        r"수용|합의|타결|채택|개정\s*결정|시행\s*결정|accepted|agreed|adopted|amended|implemented",
        t, re.I,
    ))
    corporate_case_only = (
        s(row.get("PolicyDeltaFlag")).upper() != "Y"
        and bool(re.search(
            r"기업|회사|엔비디아|nvidia|메가스피드|삼성|lg|sk|apple|intel|tsmc",
            headline, re.I,
        ))
        and bool(re.search(
            r"조사|수사|스캔들|위반\s*여부|준수\s*여부|compliance|probe|investigation",
            headline, re.I,
        ))
        and not bool(re.search(
            r"법률|법안|규정|고시|명령|개정|제정|시행|발효|부과|금지|"
            r"law|bill|rule|regulation|official notice|order|amended|effective|imposed",
            headline, re.I,
        ))
    )
    return (
        historical_headline or private_intention or company_certification
        or request_without_decision or corporate_case_only
    )


def _upstream_no_policy_delta(row: pd.Series) -> bool:
    """Honor an explicit STEP4 no-delta decision at the final visibility gate.

    A newly published article is not a new policy event when STEP4 has already
    classified it as historical/background or non-policy context.  Exact
    official Regulation documents are handled separately by the pending or
    verified official-regulation paths and are therefore not blocked here.
    """
    if s(row.get("Content Type")).lower() == "regulation":
        return False
    delta_type = s(row.get("PolicyDeltaType")).upper()
    return delta_type in {"NO_CURRENT_DELTA", "NON_POLICY_CONTEXT"}


def _historical_policy_rehash(row: pd.Series) -> bool:
    """Reject a newly posted article whose policy event is only historical.

    Publication date is not policy-delta date.  A current article describing
    an older effective/amendment date stays in the Excel audit unless the
    article also proves a new current-year amendment, extension or decision.
    """
    if s(row.get("Content Type")).lower() == "regulation":
        return False
    headline = s(row.get("Headline"))
    body = s(row.get("Article Body Evidence"))[:5000]
    if not body:
        return False
    pub = pd.to_datetime(
        row.get("Publish Date", row.get("Date", row.get("Original Publish Date"))),
        errors="coerce",
    )
    report_year = int(pub.year) if not pd.isna(pub) else datetime.now().year
    old_years = {
        int(y) for y in re.findall(r"\b(20\d{2})\b", body)
        if int(y) <= report_year - 1
    }
    if not old_years:
        return False
    old_effective = bool(re.search(
        r"20(?:0\d|1\d|2[0-5])년?[^.\n]{0,45}(?:시행|발효|개정|도입|부과)|"
        r"(?:시행|발효|개정|도입|부과)[^.\n]{0,45}20(?:0\d|1\d|2[0-5])년?|"
        r"effective[^.\n]{0,45}(?:20(?:0\d|1\d|2[0-5]))",
        body, re.I,
    ))
    current_delta = bool(re.search(
        rf"{report_year}년?[^.\n]{{0,55}}(?:시행|발효|개정|연장|조사\s*개시|예비판정|최종판정|공포)|"
        rf"(?:시행|발효|개정|연장|조사\s*개시|예비판정|최종판정|공포)[^.\n]{{0,55}}{report_year}년?",
        body, re.I,
    ))
    retrospective_title = bool(re.search(
        r"제도\s*개편|실무\s*변화\s*주목|해설|분석|가이드|총정리|"
        r"overview|guide|explainer|what.*means", headline, re.I,
    ))
    return old_effective and not current_delta and retrospective_title


def _article_event_dates(text: str) -> list[pd.Timestamp]:
    """Extract explicit policy-event dates without treating publication as event date."""
    values: list[pd.Timestamp] = []
    month_names = (
        "January|February|March|April|May|June|July|August|September|October|"
        "November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec"
    )
    patterns = [
        r"\b(20\d{2})[-./](0?[1-9]|1[0-2])[-./](0?[1-9]|[12]\d|3[01])\b",
        r"\b(20\d{2})년\s*(0?[1-9]|1[0-2])월\s*(0?[1-9]|[12]\d|3[01])일\b",
    ]
    for pattern in patterns:
        for year, month, day in re.findall(pattern, text, re.I):
            parsed = pd.to_datetime(f"{year}-{month}-{day}", errors="coerce")
            if not pd.isna(parsed):
                values.append(pd.Timestamp(parsed).normalize())
    for match in re.finditer(
        rf"\b(?:on\s+)?(0?[1-9]|[12]\d|3[01])\s+({month_names})\s+(20\d{{2}})\b|"
        rf"\b({month_names})\s+(0?[1-9]|[12]\d|3[01])(?:st|nd|rd|th)?[,]?\s+(20\d{{2}})\b",
        text, re.I,
    ):
        day, month, year = (
            match.group(1), match.group(2), match.group(3)
        ) if match.group(1) else (match.group(5), match.group(4), match.group(6))
        parsed = pd.to_datetime(f"{day} {month} {year}", errors="coerce")
        if not pd.isna(parsed):
            values.append(pd.Timestamp(parsed).normalize())
    return sorted(set(values))


def _stale_policy_event_rehash(row: pd.Series) -> bool:
    """Block a fresh explainer whose latest completed policy event is stale.

    A new publication date is not a new policy delta.  For news/commentary,
    an explainer is excluded when every explicit completed event date predates
    publication by more than fourteen days.  A future expected signature or
    effective date does not convert the explainer into a completed new event.
    """
    if s(row.get("Content Type")).lower() == "regulation":
        return False
    headline = s(row.get("Headline"))
    body = s(row.get("Article Body Evidence"))[:12000]
    if not headline or not body:
        return False
    explainer = bool(re.search(
        r"understanding|mapping|market\s+access\s+benefits?|explainer|overview|"
        r"what\s+it\s+means|guide\s+to|analysis|해설|분석|가이드|총정리|이해하기",
        headline, re.I,
    ))
    if not explainer:
        return False
    published = pd.to_datetime(
        row.get("Publish Date", row.get("Date", row.get("Original Publish Date"))),
        errors="coerce",
    )
    if pd.isna(published):
        return False
    published = pd.Timestamp(published).normalize()
    all_dates = _article_event_dates(body)
    # Page headers commonly repeat the article publication date.  Treat a
    # same-day date as a policy event only when its sentence also states an
    # operative government action.
    same_day_event = False
    if published in all_dates:
        publication_forms = [
            published.strftime("%d %B %Y"),
            published.strftime("%B %d, %Y"),
            f"{published.year}년 {published.month}월 {published.day}일",
            published.strftime("%Y-%m-%d"),
        ]
        for form in publication_forms:
            located = re.search(re.escape(form), body, re.I)
            if not located:
                continue
            nearby = body[max(0, located.start() - 120):located.end() + 120]
            if re.search(
                r"서명|체결|발효|시행|공포|개정|부과|판정|조사\s*개시|"
                r"signed|concluded|entered into force|effective|enacted|amended|"
                r"imposed|determination|investigation initiated",
                nearby, re.I,
            ):
                same_day_event = True
                break
    if same_day_event:
        return False
    completed_dates = [d for d in all_dates if d < published]
    if not completed_dates:
        return False
    latest_completed = max(completed_dates)
    return (published - latest_completed).days > 14


def _stale_market_effect_rehash(row: pd.Series) -> bool:
    """Reject current market/election stories that only reuse an old tariff.

    A fresh article about circumvention, sales, political controversy or
    commercial effects is not a fresh policy delta when its operative tariff
    was introduced in a prior year or is explicitly described as last year's
    measure.  The row remains available in the Excel audit sheet.
    """
    if s(row.get("Content Type")).lower() == "regulation":
        return False
    headline = s(row.get("Headline"))
    body = s(row.get("Article Body Evidence"))[:14000]
    if not headline or not body:
        return False
    pub = pd.to_datetime(
        row.get("Publish Date", row.get("Date", row.get("Original Publish Date"))),
        errors="coerce",
    )
    report_year = int(pub.year) if not pd.isna(pub) else datetime.now().year
    effect_story = bool(re.search(
        r"경제\s*흐름|우회\s*(?:침투|수출|통로)|시장\s*(?:반응|영향)|판매.{0,20}(?:급증|증가)|"
        r"대선\s*개입|복귀.{0,20}관세|관세.{0,20}파문|"
        r"circumvent|sidestep|market\s+(?:impact|reaction)|sales?.{0,20}(?:surge|increase)|"
        r"election\s+interference|political\s+controversy",
        headline, re.I,
    ))
    if not effect_story:
        return False
    old_year_policy = bool(re.search(
        rf"20(?:0\d|1\d|2[0-{max(0, report_year % 10 - 1)}])년?[^.\n]{{0,80}}"
        r"(?:도입|부과|시행|발효|imposed|introduced|effective)|"
        r"(?:도입|부과|시행|발효|imposed|introduced|effective)[^.\n]{0,80}"
        rf"20(?:0\d|1\d|2[0-{max(0, report_year % 10 - 1)}])년?",
        body, re.I,
    ))
    relative_old_policy = bool(re.search(
        r"지난해(?:부터|\s+초부터)?[^.\n]{0,100}(?:관세|제재|조처|조치).{0,40}"
        r"(?:부과|시행|활용)|(?:last|previous)\s+year[^.\n]{0,100}"
        r"(?:tariff|sanction|measure).{0,40}(?:imposed|introduced|implemented)",
        body, re.I,
    ))
    explicit_old_tariff = bool(re.search(
        r"2024년[^.\n]{0,90}(?:상계관세|관세).{0,40}(?:도입|부과)|"
        r"(?:상계관세|관세)[^.\n]{0,90}2024년[^.\n]{0,40}(?:도입|부과)",
        body, re.I,
    ))
    return old_year_policy or relative_old_policy or explicit_old_tariff


def _samsung_watch_scope(row: pd.Series) -> bool:
    """Require a plausible Samsung customs route, not a product buzzword alone."""
    t = _row_native_text(row)
    headline = s(row.get("Headline")).lower()
    mapped_entity_text = s(row.get("MappedEntity"))
    explicit_samsung_map = _mapped_entity_allowed(mapped_entity_text)
    # Hard negatives use the headline, which is not polluted by navigation or
    # related-news tails in a scraped article body.
    if re.search(r"(?:관세청|세관).{0,40}(?:연수|교육|전수)|(?:연수|교육|전수).{0,40}(?:관세청|세관)", headline, re.I):
        return False
    if re.search(r"fedex|페덱스", headline, re.I) and re.search(
        r"플랫폼|서비스|import tool|결제|통관\s*서류", headline, re.I
    ) and not explicit_samsung_map:
        return False
    if re.search(r"cbam|탄소국경조정", headline, re.I) and not re.search(
        r"삼성|반도체|디스플레이|배터리|전자제품|semiconductor|display|battery|electronics",
        headline, re.I,
    ) and not explicit_samsung_map:
        return False
    samsung_named = bool(re.search(
        r"삼성전자|삼성sdi|samsung electronics|samsung semiconductor|samsung sdi",
        t, re.I
    ))
    # Opinion pieces and broad commodity-price stories do not become Samsung
    # customs candidates merely because their body mentions manufacturing,
    # servers or a possible downstream cost.  They require an explicit Samsung
    # transaction map or Samsung itself in the source.
    mapped_entity_text = s(row.get("MappedEntity"))
    explicit_samsung_map = _mapped_entity_allowed(mapped_entity_text)
    if re.search(r"\[칼럼|\[기고|\[사설|오피니언|교수\s*칼럼|opinion|editorial", headline, re.I) \
       and not (samsung_named or explicit_samsung_map):
        return False
    if re.search(r"cptpp", t, re.I) and re.search(r"농지|농민|농업|농어민|가입\s*보류", t, re.I) \
       and not (samsung_named or explicit_samsung_map):
        return False
    if re.search(r"철강값|철강\s*가격|steel\s*price|공급\s*부족|페로알로이|ferroalloy", headline, re.I) \
       and not (samsung_named or explicit_samsung_map):
        return False
    customs = bool(re.search(
        r"관세|통관|품목분류|원산지|수출통제|전략물자|반덤핑|상계관세|cbam|"
        r"tariff|customs|hs\s*code|rules of origin|export control|anti-dumping|countervailing",
        t, re.I,
    ))
    electronics = bool(re.search(
        r"반도체|semiconductor|메모리|chip|스마트폰|smartphone|휴대폰|display|oled|"
        r"가전|전자제품|electronics|lg전자|엘지전자|sk하이닉스|sk hynix|tsmc|asml|"
        r"네트워크장비|배터리|battery|ai\s*서버|server|데이터센터\s*장비",
        t, re.I,
    ))
    specific_product = bool(re.search(
        r"\blfp\b|\bncm\d*\b|\bess\b\s*(?:용)?\s*배터리|에너지저장장치|\bbess\b|oled|hbm|dram|nand|"
        r"냉장고|세탁기|에어컨|tv|스마트폰|통신장비|네트워크장비|"
        r"반도체\s*(?:장비|소자|칩|메모리)|ai\s*서버|server|데이터센터\s*장비|"
        r"hs\s*(?:84|85)\d{2,}", t, re.I
    ))
    route = bool(re.search(
        r"미국\s*투자|현지\s*생산|한국.{0,20}미국|베트남|vietnam|재수출|환적|"
        r"수입|수출|import|export|re-export|transshipment|local production",
        t, re.I,
    ))
    peer_case = bool(re.search(
        r"lg전자|엘지전자|lg electronics|sk하이닉스|sk hynix|tsmc|asml|인텔|intel", t, re.I
    )) and electronics and bool(re.search(
        r"관세청|세관|관세당국|조세심판원|법원|tribunal|court|customs", t, re.I
    )) and bool(re.search(
        r"조사\s*개시|추징|과세\s*처분|심판|판결|재결|분류\s*결정|assessment|duty demand|appeal|ruling|judgment", t, re.I
    ))
    mapped_entity = mapped_entity_text
    samsung_mapped = _mapped_entity_allowed(mapped_entity)
    mapped = (
        s(row.get("EntityDirectFlag")).upper() == "Y"
        and samsung_mapped
        and bool(s(row.get("MappedHS")) or s(row.get("TradeRoute")))
    )
    ai_relevant = s(row.get("AIRelevant")).upper() == "Y"
    headline_customs_product = bool(re.search(
        r"관세|통관|품목분류|수출통제|tariff|customs|export control", headline, re.I
    )) and bool(re.search(
        r"반도체|배터리|\bbess\b|\bess\b|oled|hbm|dram|nand|가전|스마트폰|"
        r"semiconductor|battery|electronics|appliance", headline, re.I
    ))
    explicit_electronics_link = electronics and (samsung_named or bool(re.search(
        r"lg전자|엘지전자|lg electronics|sk하이닉스|sk hynix|tsmc|asml|"
        r"인텔|intel|마이크론|micron|키옥시아|kioxia|애플|apple", t, re.I
    )))
    # CustomsCaseFlag alone is never sufficient. Watch needs article-native
    # Samsung/peer electronics evidence or a complete Samsung transaction map.
    # A generic AI/technology mention is insufficient.  Article-native text
    # must identify an electronics product/peer or a specific electronic item.
    article_product_gate = headline_customs_product or (
        route and (explicit_electronics_link or specific_product) and ai_relevant
    )
    return customs and ((peer_case and ai_relevant) or mapped or article_product_gate)


def _strict_watch_gate(row: pd.Series) -> bool:
    """Watch requires a current policy signal and a concrete Samsung exposure path.

    A country, sector or product keyword is not a Samsung exposure.  The
    source must name Samsung (or carry an explicit Samsung entity mapping),
    identify a product/HS, and identify an import/export/production route.
    """
    if s(row.get("Body Verified")).upper() != "Y":
        return False
    if _direct_samsung_customs_case(row) or _transaction_evidence(row):
        return True
    if s(row.get("PolicyDeltaFlag")).upper() != "Y":
        return False
    t = _row_native_text(row)
    samsung_named = bool(re.search(
        r"삼성전자|삼성sdi|samsung electronics|samsung semiconductor|samsung sdi",
        t, re.I,
    ))
    native_product = bool(re.search(
        r"반도체|메모리|hbm|dram|nand|oled|디스플레이|스마트폰|가전|전자제품|배터리|"
        r"semiconductor|memory|display|smartphone|appliance|battery|hs\s*(?:84|85)\d+",
        t, re.I,
    ))
    native_route = bool(re.search(
        r"(?:한국|베트남|중국|인도|미국|유럽).{0,80}(?:수입|수출|생산|통관|환적)|"
        r"(?:수입|수출|생산|통관|환적).{0,80}(?:한국|베트남|중국|인도|미국|유럽)|"
        r"(?:import|export|production|customs|transshipment).{0,80}(?:korea|vietnam|china|india|u\.?s\.?|europe)",
        t, re.I,
    ))
    # AI/master mapping may enrich a source that names Samsung, but it may not
    # manufacture Samsung relevance for an unrelated sector article.
    sector_conflict = bool(re.search(
        r"철강|강판|철근|구리관|동관|steel|copper\s+tube|aluminium|알루미늄",
        s(row.get("Headline")), re.I,
    )) and not bool(re.search(
        r"삼성전자|삼성sdi|samsung electronics|samsung semiconductor|samsung sdi",
        s(row.get("Headline")), re.I,
    ))
    if sector_conflict:
        return False
    mapped_entity = _mapped_entity_allowed(row.get("MappedEntity"))
    if samsung_named:
        product = native_product or bool(s(row.get("MappedProduct")) or s(row.get("MappedHS")))
        route = native_route or bool(s(row.get("TradeRoute")))
        samsung = True
    else:
        # Without article-native Samsung, both product and route must be
        # article-native before an approved entity map can support Watch.
        product = native_product
        route = native_route
        samsung = mapped_entity and native_product and native_route
    return samsung and product and route and not _context_noise(row)


def _pending_official_regulation_watch(row: pd.Series) -> bool:
    """Keep material official policy signals visible while the document is pending.

    This is a global-policy sensing gate, not a Samsung-impact gate. It is
    deterministic and independent of AI mapping fields. A row that passes
    this gate stays in Global Context until exact evidence is verified.
    """
    if s(row.get("Content Type")).lower() != "regulation":
        return False
    if classify_official_customs_policy(row).protected:
        return True
    t = " ".join([
        s(row.get("Headline")), s(row.get("Agency")), s(row.get("Source")),
        s(row.get("URL")), s(row.get("OfficialURL")),
    ]).lower()
    official = bool(re.search(
        r"gwanbo\.go\.kr|customs\.go\.kr|unipass|motie\.go\.kr|motir\.go\.kr|moef\.go\.kr|"
        r"law\.go\.kr|federalregister\.gov|usitc\.gov|taxation-customs\.ec\.europa\.eu|"
        r"eur-lex\.europa\.eu|관보|관세청|산업통상|재정경제부|기획재정부|"
        r"federal register|international trade commission|european commission", t, re.I,
    ))
    material = bool(re.search(
        r"관세|관세평가|과세가격|통관|품목분류|수입신고|납세신고|전자문서|외국환거래|수출입대금|대외무역법|"
        r"보세|환급|fta|원산지|cbam|탄소국경조정|수출통제|전략물자|반덤핑|상계관세|세이프가드|"
        r"불공정무역행위|무역구제|무역위원회|조사절차|덤핑방지|"
        r"anti-?dumping|countervailing|safeguard|trade remedy|5fe|5fk", t, re.I,
    ))
    administrative_noise = bool(re.search(
        r"항만개발사업|도로|하천|출입국관리|식품산업|농림|축산|항공보안|"
        r"비행장개발|헬기장|공항시설|준공확인|도시계획|토지수용", t, re.I,
    ))
    unrelated_transport = bool(re.search(
        r"선박교통관제|해상교통안전|항로표지|해양사고|vessel\s+traffic|maritime\s+safety",
        t, re.I,
    ))
    return official and material and not administrative_noise and not unrelated_transport


def _mojibake_score(value: str) -> int:
    return len(re.findall(r"[ąĄµˇÁŔżŮş±ĚŽź¤ŰĹÄ]", s(value)))


def _direct_samsung_customs_case(row: pd.Series) -> bool:
    """True only for an article-native, verified action aimed at Samsung.

    A policy amendment is not required.  The trigger is an actual customs or
    export-control investigation, assessment, ruling, seizure or licence
    decision whose subject is Samsung itself.
    """
    t = _row_native_text(row)
    samsung = bool(re.search(
        r"삼성전자|삼성sdi|samsung electronics|samsung semiconductor|samsung sdi",
        s(row.get("Headline")), re.I
    )) or bool(re.search(
        r"samsung|삼성", s(row.get("MappedEntity")), re.I
    ))
    authority = bool(re.search(
        r"관세청|세관|관세당국|조세심판원|법원|상무부|산업안보국|customs|tribunal|court|department of commerce|\bbis\b", t, re.I
    ))
    concrete_action = bool(re.search(
        r"조사\s*개시|조사\s*착수|세무조사|심사\s*통지|추징\s*통지|과세\s*처분|추징|압수|적발|"
        r"품목분류\s*(?:결정|변경)|사전심사\s*결정|수출허가\s*거부|수출\s*금지|제재\s*대상|"
        r"investigation initiated|customs investigation|assessment notice|duty demand|seizure|"
        r"classification ruling|advance ruling|license denial|export ban|sanctioned", t, re.I
    ))
    speculative = bool(re.search(
        r"가능성|우려|전망|예상|검토할\s*수|may|could|might|potential", t, re.I
    )) and not concrete_action
    body_verified = s(row.get("Body Verified")).upper() == "Y"
    declared = s(row.get("DirectCustomsCaseFlag")).upper() == "Y"
    return body_verified and samsung and authority and concrete_action and not speculative and (declared or concrete_action)


_OFFICIAL_HOSTS = re.compile(
    r"(?:^|\.)(?:federalregister\.gov|govinfo\.gov|ustr\.gov|cbp\.gov|usitc\.gov|"
    r"bis\.gov|trade\.gov|customs\.go\.kr|unipass\.customs\.go\.kr|gwanbo\.go\.kr|"
    r"law\.go\.kr|motie\.go\.kr|motir\.go\.kr|moef\.go\.kr|dgft\.gov\.in|cbic\.gov\.in|"
    r"taxation-customs\.ec\.europa\.eu|eur-lex\.europa\.eu)$",
    re.I,
)


def _exact_official_document_url(value: object) -> bool:
    """Accept an exact official document, never a portal/home/search/frontmatter URL.

    This deliberately fails closed.  A rejected link is still retained as an
    article/reference URL in Excel; it simply cannot prove Core Policy.
    """
    if contract_exact_official_document_url(value):
        return True
    url = s(value)
    if not url.startswith(("http://", "https://")):
        return False
    try:
        parsed = urlparse(url)
    except Exception:
        return False
    host = (parsed.hostname or "").lower()
    if not _OFFICIAL_HOSTS.search(host):
        return False
    path = (parsed.path or "/").rstrip("/").lower()
    query = parse_qs(parsed.query)
    # Home pages, search/listing pages and Federal Register front matter are
    # navigation aids, not the exact legal/administrative document.
    if path in {"", "/", "/documents", "/notices", "/notifications"}:
        return False
    if re.search(r"/(?:search|press-releases?|news|notices?|notifications?|documents/search)$", path):
        return False
    if "frontmatter" in path or re.search(r"/fr-\d{4}-\d{2}-\d{2}-frontmatter\.pdf$", path):
        return False
    # Known document-shaped routes and identifiers.
    if re.search(
        r"(?:\.pdf$|/documents/\d{4}/\d{2}/\d{2}/[^/]+/[^/]+$|/document/[^/]+$|"
        r"/news/[^/]+-20\d{2}-\d{2}-\d{2}_[a-z]{2}$|/article/[^/]+/\d+/view$|"
        r"/viewnotice/[^/]+$|/viewlaw/[^/]+$|/lawinfo/[^/]+$|/notice/[^/]+$|"
        r"/notification/[^/]+$|/notifications/[^/]+/[^/]+$)",
        path,
        re.I,
    ):
        return True
    id_keys = {"id", "documentid", "noticeid", "lawid", "seq", "ntt_id", "nttsn", "board_seq", "article_no"}
    return any(k.lower() in id_keys and any(s(v) for v in values) for k, values in query.items())


def _official_evidence(row: pd.Series) -> bool:
    """Official evidence must be a verified original, not a media claim."""
    source_flag = s(row.get("OfficialSourceFlag")).upper() == "Y"
    source_status = s(row.get("OfficialSourceStatus")).upper() in {
        "VERIFIED", "VERIFIED_EXACT", "OFFICIAL_VERIFIED",
    }
    official_document = s(row.get("OfficialDocumentVerified")).upper() == "Y"
    exact_url = any(_exact_official_document_url(row.get(col)) for col in (
        "OfficialURL", "OfficialSourceURL",
        # An upstream Regulation row may carry the exact official link in URL.
        "URL" if s(row.get("Content Type")).lower() == "regulation" else "__none__",
    ))
    return bool(exact_url and source_flag and (source_status or official_document))


def _final_policy_stage(row: pd.Series) -> bool:
    stage = s(row.get("Policy Stage")).upper()
    return stage in {
        "ENACTED", "EFFECTIVE", "FINAL", "IMPLEMENTED", "OPERATIVE",
        "FINAL_RULE", "FINAL_DETERMINATION",
    }


def _transaction_evidence(row: pd.Series) -> bool:
    """Require an actual Samsung entity plus product/HS and a trade route."""
    entity = _mapped_entity_allowed(row.get("MappedEntity"))
    product_or_hs = bool(s(row.get("MappedProduct")) or s(row.get("MappedHS")))
    route = bool(s(row.get("TradeRoute")))
    transaction_flag = s(row.get("SamsungTransactionMapped")).upper() == "Y"
    return transaction_flag and entity and product_or_hs and route


def _action_defined(row: pd.Series) -> bool:
    plan = s(row.get("Action Plan"))
    declared = s(row.get("RequiredActionDefined")).upper() == "Y"
    owner = bool(re.search(r"owner\s*[:：]|담당(?:조직)?\s*[:：]|hq customs|법인", plan, re.I))
    deadline = bool(re.search(
        r"\d+\s*(?:영업일|일|주|개월)\s*(?:내|이내)|즉시|당일|금일|상시|기한|deadline|within\s+\d+",
        plan, re.I,
    ))
    return declared and has_substantive_text(plan, min_chars=35) and owner and deadline


def _strict_action_gate(row: pd.Series) -> bool:
    return all((
        s(row.get("PolicyDeltaFlag")).upper() == "Y",
        _official_evidence(row),
        _final_policy_stage(row) or _direct_samsung_customs_case(row),
        _transaction_evidence(row),
        _action_defined(row),
    ))


def _business_policy_change(row: pd.Series) -> bool:
    """Keep real customs-policy changes; reject commentary and unrelated sectors."""
    t = _row_native_text(row)
    headline = s(row.get("Headline"))
    body = s(row.get("Article Body Evidence"))[:1800]
    decision_text = f"{headline} {body}"
    declared_delta = s(row.get("PolicyDeltaFlag")).upper() == "Y"
    ai_field_present = "AIRelevant" in row.index and bool(s(row.get("AIRelevant")))
    ai_relevant = s(row.get("AIRelevant")).upper() == "Y"
    change_signal = bool(re.search(
        r"시행|발효|공포|개정|제정|부과|인상|인하|철회|폐지|조사\s*개시|"
        r"예비판정|최종판정|입법예고|행정예고|고시|명령|수입\s*금지|수출\s*금지|"
        r"체결|서명|타결|effective|entered into force|enacted|amended|imposed|revoked|signed|concluded|"
        r"investigation initiated|preliminary determination|final determination|official notice",
        decision_text, re.I,
    ))
    commentary = bool(re.search(
        r"\[칼럼\]|\[기고\]|\[사설\]|오피니언|전망|주가|실적|수혜주|"
        r"왜 .*관세|could|might|may impose|opinion|editorial",
        headline, re.I,
    ))
    policy_domain = bool(re.search(
        r"관세(?!사)|관세평가|과세가격|통관|보세|보세사|대외무역법|품목분류|hs\s*(?:code|코드)|원산지|fta|자유무역협정|"
        r"반덤핑|상계관세|세이프가드|무역구제|수출통제|전략물자|수입승인|수출승인|"
        r"tariff|customs|rules of origin|anti-dumping|countervailing|safeguard|"
        r"export control|import approval|trade remedy",
        decision_text, re.I,
    ))
    unrelated = bool(re.search(
        r"가상자산\s*압류|가축전염병|농축어업|농어민|타이어|유정관|풍력타워|"
        r"석유|원유|소고기|식용유|담배|전자담배|의약품|바이오|철강|강관|"
        r"항만운송사업|면세점|여행자|마약류|여권|비자",
        t, re.I,
    ))
    samsung_electronics = bool(re.search(
        r"삼성전자|samsung electronics|반도체|semiconductor|디스플레이|oled|"
        r"스마트폰|smartphone|가전|전자부품|네트워크장비|배터리|battery|"
        r"hs\s*85|hs\s*84",
        decision_text, re.I,
    ))
    # STEP4 can conservatively leave PolicyDeltaFlag=N when a media article
    # describes a concrete enactment/notice.  Keep that candidate in Context
    # (never Action) when the article-native wording itself proves a change.
    delta = declared_delta or (change_signal and not commentary)
    return (
        delta and change_signal and policy_domain and not commentary
        and (not unrelated or samsung_electronics)
        and (declared_delta or not ai_field_present or ai_relevant)
    )


def _material_trade_policy_candidate(row: pd.Series) -> bool:
    """Rescue a concrete current trade-policy event into Global Context.

    This does not promote the row to Core Policy and does not manufacture a
    Samsung link.  It prevents material trade-remedy and customs-procedure
    changes from disappearing only because STEP4 left PolicyDeltaFlag=N.
    """
    if s(row.get("Body Verified")).upper() != "Y":
        return False
    headline = s(row.get("Headline"))
    # Rescue is for concrete measures, never editorials, anniversaries or
    # local support MOUs even when a stale upstream summary mentions a rule.
    if re.search(
        r"\[데스크의\s*창\]|\[칼럼|\[기고|\[사설|오피니언|"
        r"발효\s*\d+년|시행\s*\d+년|anniversary|\d+\s*years?\s+since|"
        r"업무협약|\bmou\b|수출\s*경쟁력\s*지원|관세행정\s*지원",
        headline, re.I,
    ):
        return False
    # Deliberately exclude the full scraped body: navigation and related-news
    # tails contain unrelated policy words and previously rescued noise.
    decision_text = " ".join([
        headline, s(row.get("Direct Evidence")),
        _confirmed_fact_segment(row.get("Summary")),
    ])
    if re.search(
        r"가격.{0,20}(?:최고|급등|상승)|값.{0,20}(?:최고|급등|상승)|공급\s*부족|"
        r"price.{0,20}(?:high|rise|surge)|supply shortage",
        headline, re.I,
    ):
        return False
    private_request_only = bool(re.search(
        r"조사\s*신청|완화\s*요청|개선\s*요청|촉구|건의|petitions?|requests?|urges?",
        headline, re.I,
    )) and not bool(re.search(
        r"조사\s*개시|조사\s*착수|예비판정|최종판정|관보|고시|공고|"
        r"investigation initiated|preliminary determination|final determination|official notice",
        decision_text, re.I,
    ))
    if private_request_only:
        return False
    policy_domain = bool(re.search(
        r"반덤핑|상계관세|세이프가드|무역구제|무역\s*보호\s*조치|관세|관세평가|과세가격|통관|세관|수입신고|보세|보세사|대외무역법|원산지|"
        r"수출통제|전략물자|산업가속화법|역내산|유럽산|fta|자유무역협정|"
        r"anti-?dumping|countervailing|safeguard|trade remedy|tariff|customs|"
        r"export control|strategic item|made in europe|industrial accelerator",
        decision_text, re.I,
    ))
    current_measure = bool(re.search(
        r"\d+년\s*연장|연장(?:한다|됐다|하기로)|잠정\s*(?:조치|관세|세율)|"
        r"허용\s*추진|규정\s*변경|절차\s*변경|적용\s*확대|적용\s*축소|"
        r"개정안|법안\s*발표|조사\s*개시|예비판정|최종판정|발효|시행|부과|체결|서명|타결|"
        r"규제\s*강화|통제\s*강화|검사\s*강화|허가\s*요건|관세평가.{0,35}(?:변경|연동|산정)|"
        r"FTA.{0,30}(?:서명\s*예정|타결|발효\s*예정)|원산지\s*규정.{0,30}(?:유예|협의)|"
        r"extended?\s+(?:for\s+)?\d+\s*years?|provisional\s+(?:measure|duty)|"
        r"일시적인\s*무역\s*보호\s*조치|temporary\s+trade\s+(?:defen[cs]e|measure)|"
        r"amended|updated|implemented|imposed|signed|concluded|"
        r"tighten(?:s|ed)?\s+(?:export|customs|import)?\s*controls?|"
        r"increase(?:s|d)?\s+(?:customs|import)?\s*controls?|"
        r"new\s+(?:licen[cs]e|permit)\s+requirements?|valuation\s+ruling|"
        r"set\s+for\s+(?:december\s+)?signing|rules?\s+of\s+origin.{0,35}(?:delay|postpone)",
        decision_text, re.I,
    ))
    old_rehash = _historical_policy_rehash(row)
    return policy_domain and current_measure and not old_rehash


def _global_context_candidate(row: pd.Series) -> bool:
    """Retain verified current customs/trade events without inventing impact.

    Global Context is intentionally broader than Core Policy.  It may contain
    a body-verified enforcement, investigation, ruling, consultation or
    implementation event even while the exact official source or Samsung
    transaction mapping remains pending.  Commentary, historical background
    and unrelated-sector noise remain excluded by _context_noise.
    """
    if _non_policy_context_case(row):
        return False
    # An official, material regulation whose body is not yet verified must
    # remain visible, but it is not Samsung Watch evidence.  Keep it in Global
    # Context until the exact document and Samsung transaction link are proven.
    if _pending_official_regulation_watch(row):
        return True
    if _business_policy_change(row) or _material_trade_policy_candidate(row):
        return True
    t = _row_native_text(row)
    body_verified = s(row.get("Body Verified")).upper() == "Y"
    policy_domain = bool(re.search(
        r"관세(?!사)|관세평가|과세가격|통관|세관|보세|보세사|대외무역법|품목분류|hs\s*(?:code|코드)|원산지|fta|"
        r"반덤핑|상계관세|세이프가드|무역구제|수출통제|전략물자|"
        r"tariff|customs|rules of origin|anti-dumping|countervailing|"
        r"safeguard|export control|trade remedy", t, re.I,
    ))
    current_event = bool(re.search(
        r"시행|발효|공포|개정|제정|부과|인상|인하|철회|폐지|조사\s*개시|"
        r"예비판정|최종판정|입법예고|행정예고|고시|명령|강화|완화|단속|적발|판결|재결|"
        r"체결|서명|타결|effective|entered into force|enacted|amended|imposed|revoked|signed|concluded|"
        r"investigation initiated|preliminary determination|final determination|"
        r"official notice|ruling|judgment|enforcement", t, re.I,
    ))
    headline_event = bool(re.search(
        r"시행|발효|공포|개정|제정|부과|인상|인하|철회|폐지|조사\s*개시|"
        r"예비판정|최종판정|고시|명령|단속|적발|판결|재결|"
        r"체결|서명|타결|effective|entered into force|enacted|amended|imposed|revoked|signed|concluded|investigation initiated|"
        r"preliminary determination|final determination|official notice|ruling|judgment|enforcement",
        s(row.get("Headline")), re.I,
    ))
    ai_field_present = "AIRelevant" in row.index and bool(s(row.get("AIRelevant")))
    ai_relevant = s(row.get("AIRelevant")).upper() == "Y"
    declared_delta = s(row.get("PolicyDeltaFlag")).upper() == "Y"
    return (
        body_verified and policy_domain and current_event
        and (declared_delta or headline_event)
        and (not ai_field_present or ai_relevant)
    )


def _collapse_policy_events(d: pd.DataFrame) -> pd.DataFrame:
    if d.empty:
        return d
    out = d.copy()
    if "_score" not in out:
        score_source = out.get(
            "ExecutiveScore", out.get("Importance Score", pd.Series(0, index=out.index))
        )
        if not isinstance(score_source, pd.Series):
            score_source = pd.Series(score_source, index=out.index)
        out["_score"] = pd.to_numeric(score_source, errors="coerce").fillna(0)
    out["_quality_family"] = out.apply(_canonical_policy_family, axis=1)
    out["_official_rank2"] = (
        out.get("OfficialSourceStatus", pd.Series("", index=out.index))
        .fillna("").astype(str).str.upper().eq("VERIFIED_EXACT").astype(int)
    )
    out["_body_rank2"] = yn(out, "Body Verified").astype(int)
    out["_headline_rank2"] = out.get("Headline", pd.Series("", index=out.index)).map(
        lambda value: int(_mojibake_score(value) == 0)
    )
    out = out.sort_values(
        ["_quality_family", "_headline_rank2", "_official_rank2", "_body_rank2", "_score"],
        ascending=[True, False, False, False, False], kind="stable",
    )
    kept = []
    for family, group in out.groupby("_quality_family", sort=False, dropna=False):
        rep = group.iloc[0].copy()
        # Persist the corrected identity.  The original EventKey can be a
        # legacy AI label for a completely different policy family.
        rep["CanonicalEventKey"] = family
        rep["EventKey"] = family
        headlines = [s(x) for x in group.get("Headline", pd.Series(dtype=str)) if s(x)]
        urls = [s(x) for x in group.get("URL", pd.Series(dtype=str)) if s(x)]
        duplicate_values = group.get(
            "EventDuplicateCount", pd.Series(0, index=group.index, dtype="int64")
        )
        rep["EventDuplicateCount"] = max(
            int(pd.to_numeric(duplicate_values, errors="coerce").fillna(0).sum()),
            len(group) - 1,
        )
        rep["AlternateHeadlines"] = " | ".join(dict.fromkeys(headlines))
        rep["AlternateURLs"] = " | ".join(dict.fromkeys(urls))
        source_values = []
        for col in ("SensingInputSource", "Source File", "Source"):
            if col not in group:
                continue
            source_values.extend(s(x) for x in group[col] if s(x))
        rep["SourcePipelines"] = " | ".join(dict.fromkeys(source_values))
        rep["SourceRecordCount"] = int(len(group))
        kept.append(rep)
    return pd.DataFrame(kept).drop(
        columns=["_official_rank2", "_body_rank2", "_headline_rank2"], errors="ignore"
    )


def classify_report_layers(rows: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, pd.DataFrame]]:
    """Apply the immutable report hierarchy without forced filling.

    Action Queue requires all three gates. Core policy requires current delta
    plus official evidence. Samsung Watch holds business-relevant candidates
    with one or more gates pending. Remaining valid policy context is compact.
    """
    if rows.empty:
        empty = rows.copy()
        return empty, {k: empty.copy() for k in ["action", "core", "watch", "context", "excluded"]}
    d = rows.copy()
    for col, default in [
        ("Content Type", "News"), ("ReportLayer", "REFERENCE"),
        ("PolicyDeltaFlag", "N"), ("EvidenceGateFlag", "N"),
        ("SamsungTradeGateFlag", "N"), ("DirectConfirmedFlag", "N"),
        ("Body Verified", "N"), ("ContractReason", ""), ("DecisionStatus", "Monitoring"),
    ]:
        if col not in d: d[col] = default
    for col in ("OfficialURL", "OfficialSourceURL", "OfficialSourceStatus", "OfficialDocumentVerified"):
        if col not in d:
            d[col] = ""
        else:
            d[col] = d[col].astype("object")
    # STEP4 sometimes used Body Verified as if it proved an official source.
    # It proves only that the media/article body was extracted.  Clear the
    # official-document flag unless an exact government document URL exists.
    exact_document_any = d.apply(
        lambda r: any(_exact_official_document_url(r.get(col)) for col in (
            "OfficialURL", "OfficialSourceURL",
            "URL" if s(r.get("Content Type")).lower() == "regulation" else "__none__",
        )), axis=1,
    )
    d.loc[~exact_document_any, "OfficialDocumentVerified"] = "N"
    falsely_verified = ~exact_document_any & d["OfficialSourceStatus"].fillna("").astype(str).str.upper().isin(
        {"VERIFIED", "VERIFIED_EXACT", "OFFICIAL_VERIFIED"}
    )
    d.loc[falsely_verified, "OfficialSourceStatus"] = "PENDING_DISCOVERY"
    # Keep the AI judgement for audit, but never let it masquerade as the
    # deterministic final report decision.
    d["AI_PreliminaryImpact"] = d.get(
        "DecisionStatus", pd.Series("", index=d.index)
    ).fillna("").astype(str)
    d["SamsungEntityValidation"] = "NOT_MAPPED"
    # Excel columns that contain only blanks are read by pandas as float64.
    # Convert all mapping fields that may receive string audit values before
    # assigning "" or "N"; otherwise pandas 2.2+ raises LossySetitemError.
    for col in ("MappedEntity", "EntityDirectFlag", "SamsungTransactionMapped", "SamsungTradeGateFlag"):
        if col in d:
            d[col] = d[col].astype("object")
    mapped_present = d.get("MappedEntity", pd.Series("", index=d.index)).map(s).ne("")
    mapped_valid = d.get("MappedEntity", pd.Series("", index=d.index)).map(_mapped_entity_allowed)
    d.loc[mapped_present & mapped_valid, "SamsungEntityValidation"] = "MASTER_VERIFIED"
    d.loc[mapped_present & ~mapped_valid, "SamsungEntityValidation"] = "REJECTED_NOT_IN_MASTER"
    if "MappedEntity" in d:
        d.loc[mapped_present & ~mapped_valid, "MappedEntity"] = ""
    for col in ("EntityDirectFlag", "SamsungTransactionMapped", "SamsungTradeGateFlag"):
        if col in d:
            d.loc[mapped_present & ~mapped_valid, col] = "N"
    raw_score = d.get("ExecutiveScore", d.get("Importance Score", pd.Series(0, index=d.index)))
    if not isinstance(raw_score, pd.Series):
        raw_score = pd.Series(raw_score, index=d.index)
    d["_score"] = pd.to_numeric(raw_score, errors="coerce").fillna(0)
    blob = text_blob(d)
    native = pd.Series("", index=d.index)
    # Samsung scope must come from article-native evidence. AI summaries often
    # mention Samsung hypothetically and must never create relevance by itself.
    for col in ["Headline", "Direct Evidence", "Article Body Evidence", "Country", "Agency"]:
        if col in d: native = native + " " + d[col].fillna("").astype(str)
    native = native.str.lower()
    reg = d["Content Type"].astype(str).str.lower().eq("regulation")
    delta = yn(d, "PolicyDeltaFlag")
    evidence = yn(d, "EvidenceGateFlag")
    body = yn(d, "Body Verified")
    trade = yn(d, "SamsungTradeGateFlag")

    # Recover exact official regulation documents even when STEP4 did not set
    # the evidence flags.  An exact government document URL is stronger than
    # a missing upstream flag; listing/search pages are still rejected by
    # _exact_official_document_url.
    exact_official_regulation = reg & d.apply(
        lambda r: any(_exact_official_document_url(r.get(col)) for col in (
            "OfficialURL", "OfficialSourceURL", "URL"
        )), axis=1,
    )
    if exact_official_regulation.any():
        d.loc[exact_official_regulation, "OfficialSourceFlag"] = "Y"
        d.loc[exact_official_regulation, "OfficialDocumentVerified"] = "Y"
        d.loc[exact_official_regulation, "OfficialSourceStatus"] = "VERIFIED_EXACT"
        d.loc[exact_official_regulation, "EvidenceGateFlag"] = "Y"
        for idx in d.index[exact_official_regulation]:
            if not s(d.at[idx, "OfficialURL"] if "OfficialURL" in d else ""):
                d.at[idx, "OfficialURL"] = s(d.at[idx, "URL"])

    # A regulation listing is not automatically a material policy change.
    # The original body still has to prove a new enactment/amendment/notice.
    official_mask = d.apply(_official_evidence, axis=1)
    evidence = evidence & official_mask
    d.loc[~official_mask, "EvidenceGateFlag"] = "N"

    customs_operation = blob.str.contains(
        r"외국환거래규정|수출입대금|납세신고\s*정정|수입신고\s*정정|전자문서\s*변경|5fe|5fk|품목번호\s*연계표",
        regex=True, na=False,
    )
    d.loc[customs_operation, "PolicyDeltaFlag"] = "Y"
    delta = delta | customs_operation

    # Defensive event-family merge. The same KCS table or FTA event is often
    # reported by several outlets. Propagate the strongest gate evidence to
    # the family and keep one representative article.
    d["_family"] = d.get("EventKey", pd.Series("", index=d.index)).fillna("").astype(str)
    kcs_family = native.str.contains(r"품목번호\s*연계표|hs code cross-reference|한.?미\s*품목번호", regex=True, na=False) & native.str.contains(r"관세청|korea customs service", regex=True, na=False)
    fta_family = native.str.contains("메르코수르", regex=False, na=False) & native.str.contains("싱가포르", regex=False, na=False) & native.str.contains("fta", regex=False, na=False)
    d.loc[kcs_family, "_family"] = "KR_US_ADDITIONAL_TARIFF_HS_CROSS_REFERENCE"
    d.loc[fta_family, "_family"] = "MERCOSUR_SINGAPORE_FTA_EFFECTIVE"
    for family in ["KR_US_ADDITIONAL_TARIFF_HS_CROSS_REFERENCE", "MERCOSUR_SINGAPORE_FTA_EFFECTIVE"]:
        members = d["_family"].eq(family)
        if not members.any(): continue
        if yn(d.loc[members], "PolicyDeltaFlag").any() or family.startswith("KR_US_"):
            d.loc[members, "PolicyDeltaFlag"] = "Y"
        if yn(d.loc[members], "EvidenceGateFlag").any():
            d.loc[members, "EvidenceGateFlag"] = "Y"
    d["_evidence_rank"] = yn(d, "EvidenceGateFlag").astype(int)
    d["_delta_rank"] = yn(d, "PolicyDeltaFlag").astype(int)
    d = d.sort_values(["_evidence_rank", "_delta_rank", "_score"], ascending=[False, False, False], kind="stable")
    has_family = d["_family"].astype(str).str.strip().ne("")
    family_rows = d[has_family].drop_duplicates("_family", keep="first")
    d = pd.concat([family_rows, d[~has_family]], axis=0).sort_values("_score", ascending=False, kind="stable")
    # Cross-publisher event identity is re-evaluated after STEP4 enrichment.
    # This prevents the same policy from occupying several report rows merely
    # because publishers used different titles or country strings.
    before_event_collapse = len(d)
    d = _collapse_policy_events(d).reset_index(drop=True)
    if len(d) != before_event_collapse:
        print(f"[STEP5 EVENT DEDUP] {before_event_collapse} -> {len(d)} / removed={before_event_collapse-len(d)}")
    blob = text_blob(d)
    native = pd.Series("", index=d.index)
    for col in ["Headline", "Direct Evidence", "Article Body Evidence", "Country", "Agency"]:
        if col in d: native = native + " " + d[col].fillna("").astype(str)
    native = native.str.lower()
    reg = d["Content Type"].astype(str).str.lower().eq("regulation")
    delta = yn(d, "PolicyDeltaFlag")
    evidence = d.apply(_official_evidence, axis=1)
    body_verified = yn(d, "Body Verified")
    trade = yn(d, "SamsungTradeGateFlag")
    strict_action = d.apply(_strict_action_gate, axis=1)
    business_change = d.apply(_business_policy_change, axis=1)

    # Normalize the policy taxonomy from article-native evidence.  STEP4 can
    # occasionally label an AD/CVD investigation as CBAM because both mention
    # carbon/steel products; the operative legal instrument controls.
    trade_remedy = native.str.contains(
        r"반덤핑|덤핑방지|상계관세|세이프가드|무역구제|"
        r"anti-?dumping|countervailing|safeguard|trade remedy",
        regex=True, na=False,
    )
    d.loc[trade_remedy, "Issue"] = "TRADE_REMEDY"
    # FTA/origin instruments are not trade remedies.  Correct an upstream
    # taxonomy error only when the article-native evidence contains an FTA
    # signal and no AD/CVD/safeguard instrument.
    headline_native = d.get("Headline", pd.Series("", index=d.index)).fillna("").astype(str).str.lower()
    fta_policy = headline_native.str.contains(
        r"\bfta\b|자유무역협정|포괄적.?점진적.?환태평양경제동반자협정|\bcptpp\b|"
        r"free\s+trade\s+agreement|rules?\s+of\s+origin|원산지",
        regex=True, na=False,
    ) & ~headline_native.str.contains(
        r"반덤핑|덤핑방지|상계관세|세이프가드|무역구제|"
        r"anti-?dumping|countervailing|safeguard|trade remedy",
        regex=True, na=False,
    )
    d.loc[fta_policy, "Issue"] = "ORIGIN_FTA"

    samsung_scope = d.apply(_samsung_watch_scope, axis=1)
    declared_excluded = d["ReportLayer"].astype(str).str.upper().eq("EXCLUDED") | d.get("DecisionStatus", "").astype(str).str.lower().eq("excluded")
    substantive_customs = native.str.contains(
        r"통관지원|통관\s*지원|세관상호지원|세관\s*상호지원|관세협력|관세\s*협력|"
        r"합동단속|합동\s*단속|위조상품|위조\s*상품|국경단계|지식재산권\s*보호|"
        r"customs\s*(?:assistance|cooperation|enforcement)|counterfeit",
        regex=True, na=False,
    )
    administrative_only = native.str.contains(
        r"채용|입찰|교육생\s*모집|설명회\s*개최|행사\s*안내|공고\s*마감|"
        r"recruitment|tender\s+notice|training\s+registration",
        regex=True, na=False,
    ) & ~substantive_customs
    # General customs cooperation is context, not Samsung Watch. Rescue an
    # excluded row only when the strict Samsung scope is independently met.
    strict_samsung_scope_pre = d.apply(_samsung_watch_scope, axis=1)
    rescued_customs = declared_excluded & substantive_customs & strict_samsung_scope_pre
    d.loc[rescued_customs, "ReportLayer"] = "SAMSUNG_WATCH"
    d.loc[rescued_customs, "ContractReason"] = (
        "관세당국 간 통관지원·단속 협력 내용 확인: 삼성전자 관련 품목·법인·적용범위 추가 검증 필요"
    )
    d.loc[rescued_customs, "Missing Facts"] = (
        "공식 MOU·협정 원문 | 대상 품목·법인 | 적용 시점 | 통관지원 연락창구·단속 절차"
    )
    direct_case = d.apply(_direct_samsung_customs_case, axis=1)
    customs_case = yn(d, "CustomsCaseFlag")
    pending_regulation = d.apply(_pending_official_regulation_watch, axis=1)
    # CustomsCaseFlag is only a case-type hint. It cannot promote a row by
    # itself. Strict article-native Samsung scope is mandatory.
    # Never promote a row merely because STEP4/AI set SamsungTradeGateFlag.
    # Promotion requires article-native Samsung/electronics evidence or a
    # direct Samsung customs case.  A pending official regulation is visible
    # in Global Context, but must never be promoted to Samsung Watch by itself.
    strict_watch = d.apply(_strict_watch_gate, axis=1)
    protected_watch = direct_case | strict_watch | rescued_customs
    context_noise = d.apply(_context_noise, axis=1)
    historical_rehash = d.apply(_historical_policy_rehash, axis=1)
    stale_event_rehash = d.apply(_stale_policy_event_rehash, axis=1)
    stale_market_rehash = d.apply(_stale_market_effect_rehash, axis=1)
    material_trade_policy = d.apply(_material_trade_policy_candidate, axis=1)
    # Final visibility contract: a news row must carry an explicit current
    # policy delta.  The only exception is an official regulation/gazette
    # candidate whose exact document is still being recovered.
    # Concrete current customs/trade measures discovered through verified
    # media remain visible while the exact government document is recovered.
    # Samsung relevance is not required for Global Context.
    non_policy_context = d.apply(_non_policy_context_case, axis=1)
    upstream_no_delta = d.apply(_upstream_no_policy_delta, axis=1)
    # A rescue candidate may bypass an inconclusive STEP4 delta flag, but it
    # must never override an explicit non-policy decision or article-native
    # editorial/history noise.  This ordering blocks anniversary columns and
    # company investigations while retaining concrete customs measures.
    material_trade_policy = (
        material_trade_policy
        & ~d["PolicyDeltaType"].fillna("").astype(str).str.upper().eq("NON_POLICY_CONTEXT")
    )
    context_protected = pending_regulation | material_trade_policy
    # An official material-policy listing is a sensing success even when its
    # exact document is pending. Generic AI/no-delta/history gates may not
    # erase it. The sensing gate itself rejects administrative notices.
    generic_exclusion = (
        administrative_only | historical_rehash | stale_event_rehash
        | stale_market_rehash | non_policy_context | upstream_no_delta
    )
    excluded_mask = (generic_exclusion & ~context_protected) | (
        (declared_excluded | context_noise) & ~protected_watch & ~context_protected
    )
    # Direct requires official evidence, an actual mapped transaction and an
    # executable owner/deadline. A media report about a Samsung investigation
    # remains Urgent Verification until those gates are closed.
    action_mask = ~excluded_mask & strict_action
    core_mask = ~excluded_mask & ~action_mask & business_change & evidence & body_verified
    watch_mask = (
        ~excluded_mask & ~action_mask & ~core_mask
        & protected_watch
    )

    action = d[action_mask].sort_values("_score", ascending=False, kind="stable").head(3).copy()
    core = d[core_mask].sort_values("_score", ascending=False, kind="stable").head(5).copy()
    watch = d[watch_mask].sort_values("_score", ascending=False, kind="stable").head(10).copy()
    watch = sort_by_country_and_publish_date(watch)
    used = set(action.index) | set(core.index) | set(watch.index)
    context_eligible = (
        (d["PolicyDeltaFlag"].fillna("").astype(str).str.upper().eq("Y")
         & d.apply(_global_context_candidate, axis=1))
        | pending_regulation | material_trade_policy
    )
    context_candidates = d[
        ~excluded_mask & ~d.index.isin(used) & context_eligible
    ].copy()
    context = context_candidates.sort_values("_score", ascending=False, kind="stable").head(20).copy()
    used |= set(context.index)
    excluded = d[excluded_mask | ~d.index.isin(used)].copy()

    # Every canonical event must have exactly one final disposition.  Items
    # beyond a display cap are preserved in Excluded with an explicit reason;
    # they are never silently dropped.
    qualifying_layer = pd.Series("", index=d.index, dtype="object")
    qualifying_layer.loc[action_mask] = "ACTION_QUEUE"
    qualifying_layer.loc[core_mask] = "CORE_POLICY"
    qualifying_layer.loc[watch_mask] = "SAMSUNG_WATCH"
    qualifying_layer.loc[~excluded_mask & context_eligible & qualifying_layer.eq("")] = "GLOBAL_CONTEXT"
    excluded["OmissionReason"] = "QUALITY_GATE_NOT_MET"
    overflow = excluded.index.to_series().map(qualifying_layer).fillna("").ne("")
    excluded.loc[overflow, "OmissionReason"] = (
        "DISPLAY_CAP_OVERFLOW:" + excluded.index.to_series().map(qualifying_layer).fillna("")
    ).loc[overflow]

    for frame, layer, status, reason in [
        (action, "ACTION_QUEUE", "Action Required", "삼성전자를 직접 대상으로 한 관세·품목분류·수출통제 조치 확인"),
        (core, "CORE_POLICY", "Core Policy", "신규 정책 변화와 공식 근거 확인"),
        (watch, "SAMSUNG_WATCH", "Urgent Verification", "삼성 제품·법인·거래 관련성이 높으나 공식근거 또는 거래 매핑 추가 확인 필요"),
        (context, "GLOBAL_CONTEXT", "Global Context", "삼성 직접 영향은 미확인이나 신규 글로벌 통상정책 흐름으로 관리"),
        (excluded, "EXCLUDED", "Excluded", "리포트 표시 요건 미충족; Excel 감사자료에 보관"),
    ]:
        frame["ReportSection"] = layer
        frame["ReportLayer"] = layer
        frame["FinalDisposition"] = layer
        frame["DecisionStatus"] = status
        frame["FinalDecisionStatus"] = status
        frame["FinalReportLayer"] = layer
        frame["ContractReason"] = reason
        # Never carry STEP4's broad SUPPORTED label into the final report.
        # Recalculate from the exact official URL/status and article body.
        if not frame.empty:
            frame["EvidenceStatus"] = frame.apply(evidence_status, axis=1)
    if not core.empty:
        proposed = core.get("Policy Stage", pd.Series("", index=core.index)).fillna("").astype(str).str.upper().isin(
            {"PROPOSAL", "PROPOSED", "PROPOSED_OR_MONITORING", "DRAFT", "CONSULTATION", "FORECAST", "ANNOUNCED"}
        )
        core.loc[proposed, "DecisionStatus"] = "Scenario Analysis"
        core.loc[~proposed, "DecisionStatus"] = "Monitoring"
    if not watch.empty:
        # A plausible industry route is a candidate, not a verified Samsung
        # transaction.  Set Y only for an article-native Samsung case or a
        # complete entity/product-or-HS/route mapping.
        verified_watch_scope = watch.apply(
            lambda r: _direct_samsung_customs_case(r) or _transaction_evidence(r), axis=1
        )
        watch["SamsungTradeGateFlag"] = "N"
        watch.loc[verified_watch_scope, "SamsungTradeGateFlag"] = "Y"
        proposed = watch.get("Policy Stage", pd.Series("", index=watch.index)).fillna("").astype(str).str.upper().isin(
            {"PROPOSAL", "PROPOSED", "PROPOSED_OR_MONITORING", "DRAFT", "CONSULTATION", "FORECAST", "ANNOUNCED"}
        )
        watch.loc[proposed, "DecisionStatus"] = "Scenario Analysis"
    for frame in (action, core, watch, context, excluded):
        frame["FinalDecisionStatus"] = frame["DecisionStatus"]
        frame["FinalReportLayer"] = frame["ReportLayer"]
    visible = pd.concat([action, core, watch, context], ignore_index=True, sort=False)

    disposition_frames = [action, core, watch, context, excluded]
    disposition_indices = [idx for frame in disposition_frames for idx in frame.index.tolist()]
    missing_indices = sorted(set(d.index) - set(disposition_indices))
    repeated_indices = sorted({idx for idx in disposition_indices if disposition_indices.count(idx) > 1})
    if missing_indices or repeated_indices or len(disposition_indices) != len(d):
        raise RuntimeError(
            "FINAL DISPOSITION CONTRACT VIOLATION: "
            f"input={len(d)} accounted={len(disposition_indices)} "
            f"missing={missing_indices} repeated={repeated_indices}"
        )
    helper_cols = ["_score", "_family", "_evidence_rank", "_delta_rank", "_quality_family"]
    visible = visible.drop(columns=helper_cols, errors="ignore")
    layers = {"action": action.drop(columns=helper_cols, errors="ignore"),
              "core": core.drop(columns=helper_cols, errors="ignore"),
              "watch": watch.drop(columns=helper_cols, errors="ignore"),
              "context": context.drop(columns=helper_cols, errors="ignore"),
              "excluded": excluded.drop(columns=helper_cols, errors="ignore")}
    return visible, layers


def concise(v, limit=180) -> str:
    value = s(v)
    return value if len(value) <= limit else value[:limit - 1].rstrip() + "…"


# Evidence-first structured briefing contract. AI-written Summary/Analysis
# may explain a verified fact, but can never create an evidence status.
_UNKNOWN_MARKERS = {
    "", "nan", "none", "n/a", "na", "미확인", "확인 필요", "본문에서 확인 불가",
    "원문에서 확인 불가", "미정", "unknown", "not identified", "not_identified",
}


def known(v) -> bool:
    return s(v).strip().lower() not in _UNKNOWN_MARKERS


def first_known(row: pd.Series, *cols: str, default: str = "확인 필요") -> str:
    for col in cols:
        value = s(row.get(col)).strip()
        if known(value):
            return value
    return default


def evidence_status(row: pd.Series) -> str:
    official_url = first_known(row, "OfficialURL", "OfficialSourceURL", default="")
    source_status = s(row.get("OfficialSourceStatus")).upper()
    url_blob = " ".join([
        official_url, s(row.get("URL")), s(row.get("Agency")), s(row.get("Source")),
    ])
    document = _official_evidence(row) and official_url.startswith(("http://", "https://"))
    if document:
        return "OFFICIAL_DOCUMENT_VERIFIED"
    listing = bool(re.search(
        r"gwanbo\.go\.kr|federalregister\.gov/documents/current|eur-lex\.europa\.eu|"
        r"관보|official\s+gazette|official\s+listing",
        url_blob, re.I,
    )) or source_status in {"LISTING_VERIFIED", "OFFICIAL_LISTING", "GAZETTE_LISTING"}
    if listing:
        return "OFFICIAL_LISTING_VERIFIED / DOCUMENT_PENDING"
    official_pending = (
        s(row.get("Content Type")).lower() == "regulation"
        or source_status in {"PENDING", "OFFICIAL_PENDING", "DOCUMENT_PENDING"}
        or s(row.get("OfficialSourceFlag")).upper() == "Y"
    )
    if official_pending:
        return "OFFICIAL_DOCUMENT_PENDING"
    return "MEDIA_ONLY"


def validate_final_contract(visible: pd.DataFrame, layers: dict[str, pd.DataFrame]) -> None:
    """Fail closed when a final report violates an executive-layer contract."""
    violations: list[str] = []

    watch = layers.get("watch", pd.DataFrame())
    if not watch.empty:
        watch_body = watch.apply(lambda r: s(r.get("Body Verified")).upper() == "Y", axis=1)
        watch_scope = watch.apply(_strict_watch_gate, axis=1)
        bad = watch.loc[~(watch_body & watch_scope)]
        if not bad.empty:
            violations.append(
                "WATCH_GATE=" + " | ".join(bad.get("Headline", pd.Series(dtype=str)).astype(str).tolist())
            )

    core = layers.get("core", pd.DataFrame())
    if not core.empty:
        bad = core.loc[~core.apply(_official_evidence, axis=1)]
        if not bad.empty:
            violations.append(
                "CORE_OFFICIAL=" + " | ".join(bad.get("Headline", pd.Series(dtype=str)).astype(str).tolist())
            )

    action = layers.get("action", pd.DataFrame())
    if not action.empty:
        bad = action.loc[~action.apply(_strict_action_gate, axis=1)]
        if not bad.empty:
            violations.append(
                "ACTION_GATE=" + " | ".join(bad.get("Headline", pd.Series(dtype=str)).astype(str).tolist())
            )

    # Coverage is the primary product contract. A material official policy
    # signal may be pending, but it may never silently disappear into Excluded.
    excluded = layers.get("excluded", pd.DataFrame())
    if not excluded.empty:
        missed = excluded.loc[excluded.apply(_pending_official_regulation_watch, axis=1)]
        if not missed.empty:
            violations.append(
                "OFFICIAL_POLICY_PENDING_EXCLUDED="
                + " | ".join(missed.get("Headline", pd.Series(dtype=str)).astype(str).tolist())
            )

    if not visible.empty:
        families = visible.apply(_canonical_policy_family, axis=1)
        duplicated = visible.loc[families.duplicated(keep=False)]
        if not duplicated.empty:
            violations.append(
                "EVENT_DUPLICATE="
                + " | ".join(duplicated.get("Headline", pd.Series(dtype=str)).astype(str).tolist())
            )
        bad_status = visible.get("EvidenceStatus", pd.Series("", index=visible.index)).astype(str).eq("SUPPORTED")
        if bad_status.any():
            violations.append("EVIDENCE_LABEL=SUPPORTED")
        verified = visible.get("EvidenceStatus", pd.Series("", index=visible.index)).astype(str).eq("VERIFIED")
        bad_verified = visible.loc[verified & ~visible.apply(lambda r: bool(official_link(r)), axis=1)]
        if not bad_verified.empty:
            violations.append(
                "VERIFIED_WITHOUT_EXACT_DOCUMENT="
                + " | ".join(bad_verified.get("Headline", pd.Series(dtype=str)).astype(str).tolist())
            )

    if violations:
        raise RuntimeError("FINAL REPORT CONTRACT VIOLATION: " + "; ".join(violations))
    print("[STEP5 FINAL CONTRACT] action/watch/core/evidence/dedup violations=0")


def official_link(row: pd.Series) -> str:
    for col in ("OfficialURL", "OfficialSourceURL", "URL"):
        if col == "URL" and s(row.get("Content Type")).lower() != "regulation":
            continue
        url = s(row.get(col))
        if _exact_official_document_url(url):
            return url
    return ""


def _source_evidence_text(row: pd.Series) -> str:
    """Text that came from the source article/document, excluding AI prose."""
    return " ".join(filter(None, [
        s(row.get("Headline")), s(row.get("Direct Evidence")),
        s(row.get("Article Body Evidence")), s(row.get("AffectedProduct")),
        s(row.get("AffectedHS")), s(row.get("Agency")), s(row.get("Country")),
    ]))


def _grounded_narrative(candidate: object, evidence: str, fallback: str) -> str:
    """Use AI prose only when its material anchors exist in source evidence."""
    text = s(candidate)
    if not known(text):
        return fallback
    evidence_cf = evidence.casefold()
    candidate_cf = text.casefold()
    numbers = set(re.findall(r"(?<!\w)\d+(?:[.,]\d+)?%?(?!\w)", candidate_cf))
    evidence_numbers = set(re.findall(r"(?<!\w)\d+(?:[.,]\d+)?%?(?!\w)", evidence_cf))
    if numbers - evidence_numbers:
        return fallback
    tokens = {
        token for token in re.findall(r"[a-z]{4,}|[가-힣]{2,}", candidate_cf)
        if token not in {"대한", "관련", "통해", "위해", "경우", "정책", "기사", "확인", "필요"}
    }
    if not tokens:
        return fallback
    matched = sum(token in evidence_cf for token in tokens)
    return text if matched / len(tokens) >= 0.34 else fallback


def _confirmed_fact_segment(value: object) -> str:
    """Remove explicitly unverified tails before rendering a fact summary."""
    text = s(value)
    if not text:
        return ""
    match = re.search(r"\[확인\s*사실\]\s*(.*?)(?=\[미확인\]|$)", text, re.I)
    if match:
        return s(match.group(1))
    return re.split(r"\[미확인\]|미확인\s*사항\s*[:：]", text, maxsplit=1, flags=re.I)[0].strip()


def analysis_record(row: pd.Series) -> dict[str, str]:
    # Recalculate presentation status from verifiable fields.  STEP4's
    # EvidenceStatus may label a media-body extraction as SUPPORTED even when
    # no exact official document URL exists.
    status = evidence_status(row)
    evidence_text = _source_evidence_text(row)
    headline = s(row.get("Headline")) or "정책 신호"
    changed_fallback = f"원문에서 확인된 정책 신호: {headline}"
    changed_candidate = _confirmed_fact_segment(first_known(row, "WhatChanged", "Summary"))
    changed = _grounded_narrative(changed_candidate, evidence_text, changed_fallback)
    direct_supported = _direct_samsung_customs_case(row) or _transaction_evidence(row)
    candidate_supported = _samsung_watch_scope(row)
    policy_contract = classify_official_customs_policy(row)
    if direct_supported:
        impact = _grounded_narrative(
            first_known(row, "SamsungImpactPath", "AI Analysis"),
            evidence_text,
            "[확인] 삼성전자 대상 조치 또는 거래 매핑이 확인됐습니다. 세부 적용범위는 원문과 거래자료로 재확인합니다.",
        )
        impact_level = "CONFIRMED"
    elif candidate_supported:
        product = first_known(row, "AffectedProduct", "MappedProduct", default="관련 산업·기술")
        impact = (
            f"[합리적 추론] {product} 관련 정책이므로 삼성전자 영향 후보입니다. "
            "삼성 법인·품목·HS·거래경로의 직접 연결은 아직 확인되지 않았습니다."
        )
        impact_level = "INFERENCE"
    elif policy_contract.protected:
        impact = "[검토 필요] " + policy_contract.samsung_impact_path
        impact_level = "POLICY_SCOPE"
    else:
        impact = "[미확인] 삼성전자 법인·품목·HS·거래경로와의 직접 연결은 확인되지 않았습니다."
        impact_level = "UNCONFIRMED"
    if _strict_action_gate(row):
        action = concise(first_known(row, "RecommendedAction", "Action Plan"), 300)
    elif policy_contract.protected:
        action = concise(policy_contract.recommended_action, 300)
    else:
        action = "공식 원문, 적용 품목·HS, 대상 법인 및 거래경로를 확인한 뒤 조치 여부를 결정합니다."
    return {
        "evidence": status,
        "effective": first_known(row, "EffectiveDate", "effective_date_hint"),
        "product": first_known(row, "AffectedProduct", "MappedProduct"),
        "hs": first_known(row, "AffectedHS", "MappedHS", "hs_hint"),
        "stage": first_known(row, "PolicyStageDisplay", "Policy Stage", "PolicyDeltaType"),
        "changed": concise(changed, 330),
        "impact": concise(impact, 360),
        "impact_level": impact_level,
        "action": action,
        "missing": concise(
            policy_contract.verification_needed if policy_contract.protected
            else first_known(row, "VerificationNeeded", "Missing Facts"), 220
        ),
        "official_url": official_link(row),
    }


def health_summary() -> dict[str, int]:
    result = {"OK_NEW": 0, "NO_NEW": 0, "PARSE_ZERO": 0, "FAIL": 0, "OFFICIAL_PENDING": 0}
    health = read_excel_safe(HEALTH_FILE)
    if health.empty:
        return result
    status_col = next((c for c in ["HealthStatus", "health_status", "final_status", "status", "zero_yield_status"] if c in health), None)
    if not status_col:
        return result
    site_col = next((c for c in [
        "SiteKey", "site_key", "Site ID", "site_id", "Site", "site",
        "SiteName", "site_name", "Agency", "Source", "URL", "url",
    ] if c in health), None)
    time_col = next((c for c in [
        "DiagnosedAt", "diagnosed_at", "CheckedAt", "checked_at",
        "RunDateTime", "run_datetime", "Timestamp", "timestamp",
        "CrawlTime", "crawl_time", "DateTime", "datetime", "Date", "date",
    ] if c in health), None)
    latest = health.copy()
    if site_col:
        latest["_site_key"] = latest[site_col].fillna("").astype(str).str.strip()
        blank = latest["_site_key"].eq("")
        latest.loc[blank, "_site_key"] = [f"__ROW_{i}" for i in latest.index[blank]]
        latest["_row_order"] = range(len(latest))
        if time_col:
            latest["_diagnosed_at"] = pd.to_datetime(latest[time_col], errors="coerce")
            latest = latest.sort_values(
                ["_site_key", "_diagnosed_at", "_row_order"],
                ascending=[True, True, True], na_position="first", kind="stable",
            )
        latest = latest.drop_duplicates("_site_key", keep="last")
    values = latest[status_col].fillna("").astype(str).str.upper().str.strip()
    result["OK_NEW"] = int(values.str.contains(r"^OK|VALID_REGULATION", regex=True).sum())
    result["NO_NEW"] = int(values.str.contains("NO_NEW", regex=False).sum())
    result["PARSE_ZERO"] = int(values.str.contains("PARSE_ZERO|PARTIAL_COVERAGE", regex=True).sum())
    result["FAIL"] = int(values.str.contains("FAIL|BLOCKED|ERROR", regex=True).sum())
    return result


def health_audit_rows() -> pd.DataFrame:
    """Expose latest site-level health evidence in the audit workbook."""
    standard = [
        "Site", "Status", "Found", "Valid", "LatestPostDate",
        "FailureReason", "RetryOrParser", "CheckedAt",
    ]
    health = read_excel_safe(HEALTH_FILE)
    if health.empty:
        return pd.DataFrame(columns=standard)

    def pick(*names):
        return next((name for name in names if name in health.columns), None)

    site = pick("SiteKey", "site_key", "SiteName", "site_name", "Site", "site", "Agency", "Source")
    status = pick("HealthStatus", "health_status", "final_status", "status", "zero_yield_status")
    found = pick("found_count", "FoundCount", "found", "raw_count", "candidate_count")
    valid = pick("valid_count", "ValidCount", "valid", "collected_count", "final_count")
    latest = pick("latest_post_date", "LatestPostDate", "recent_post_date", "latest_date")
    reason = pick("failure_reason", "FailureReason", "zero_yield_reason", "error", "message")
    retry = pick("retry_path", "RetryPath", "parser", "Parser", "rescue_method")
    checked = pick("DiagnosedAt", "diagnosed_at", "CheckedAt", "checked_at", "Timestamp", "timestamp", "DateTime")

    out = pd.DataFrame(index=health.index)
    for target, source in [
        ("Site", site), ("Status", status), ("Found", found), ("Valid", valid),
        ("LatestPostDate", latest), ("FailureReason", reason),
        ("RetryOrParser", retry), ("CheckedAt", checked),
    ]:
        out[target] = health[source] if source else ""
    out["_order"] = range(len(out))
    if site:
        out["_site"] = out["Site"].fillna("").astype(str).str.strip()
        out.loc[out["_site"].eq(""), "_site"] = "__ROW_" + out.index.astype(str)
        out["_time"] = pd.to_datetime(out["CheckedAt"], errors="coerce")
        out = out.sort_values(["_site", "_time", "_order"], kind="stable", na_position="first")
        out = out.drop_duplicates("_site", keep="last")
    return out[standard].reset_index(drop=True)


def conclusion_lines(layers: dict[str, pd.DataFrame], health: dict[str, int]) -> list[str]:
    action, core, watch = layers["action"], layers["core"], layers["watch"]
    context = layers["context"]
    confirmed = pd.concat([action, core], ignore_index=True, sort=False)
    confirmed_count = int(confirmed.apply(_official_evidence, axis=1).sum()) if len(confirmed) else 0
    pending = int(health.get("OFFICIAL_PENDING", 0))
    line1 = (
        f"금일 공식 원문으로 확인된 신규 글로벌 관세·통상 정책은 {confirmed_count}건입니다."
        if confirmed_count
        else (
            f"신규 관세·통상 정책 후보 {pending}건을 감지했으며 공식 원문을 검증 중입니다."
            if pending
            else "금일 공식 원문으로 확인된 신규 글로벌 관세·통상 정책은 없습니다."
        )
    )
    line2 = (
        f"삼성전자 거래에 직접 영향을 미치는 확정 정책은 {len(action)}건입니다."
        if len(action)
        else "삼성전자 거래에 직접 영향을 미치는 확정 정책은 없습니다."
    )
    if len(watch):
        headline = concise(watch.iloc[0].get("Headline"), 58)
        line3 = f"긴급 확인 대상 {len(watch)}건 중 우선 검토사항은 ‘{headline}’입니다."
    elif len(core):
        headline = concise(core.iloc[0].get("Headline"), 58)
        line3 = f"공식근거가 확인된 핵심 정책 {len(core)}건 중 우선 검토사항은 ‘{headline}’입니다."
    elif len(context):
        line3 = f"삼성 직접 연결은 미확정이며 글로벌 정책 흐름 {len(context)}건을 모니터링합니다."
    else:
        line3 = "신규 정책 없음과 수집 실패를 구분해 기존 고위험 정책의 변동 여부를 계속 확인합니다."
    return [line1, line2, line3]


def summary_counter(layers: dict[str, pd.DataFrame], health: dict[str, int]) -> str:
    return (f"※ 삼성전자 본·지사 직접 영향 {len(layers['action'])}건, 핵심 정책 {len(layers['core'])}건, "
            f"삼성 관련 확인 후보 {len(layers['watch'])}건, 수집상태 FAIL {health['FAIL']}건, "
            f"PARSE_ZERO {health['PARSE_ZERO']}건, 공식 원문 미확인 {health['OFFICIAL_PENDING']}건.")


def sort_by_country_and_publish_date(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return frame.copy()
    out = frame.copy()
    out["_country_sort"] = out.get("Country", pd.Series("", index=out.index)).fillna("").astype(str).str.casefold()
    date_values = pd.Series(pd.NaT, index=out.index, dtype="datetime64[ns]")
    # Prefer timestamp-bearing source fields for newest-first ordering. The
    # normalized Original Publish Date may intentionally contain date only.
    for col in ("Publish Date", "Date", "Original Publish Date"):
        if col in out:
            date_values = date_values.fillna(pd.to_datetime(out[col], errors="coerce"))
    out["_date_sort"] = date_values
    return out.sort_values(
        ["_country_sort", "_date_sort"], ascending=[True, False],
        na_position="last", kind="stable",
    ).drop(columns=["_country_sort", "_date_sort"])


def empty_message(label: str) -> str:
    return {
        "action": "금일 삼성전자 거래에 직접 영향과 실행조치가 모두 확인된 정책은 없습니다.",
        "core": "공식근거가 확인된 신규 중요 정책은 없습니다.",
        "watch": "추가 확인이 필요한 삼성전자 관련 관세정책 후보는 없습니다.",
        "context": "보고기준을 충족한 글로벌 관세정책 변화는 없습니다.",
    }[label]


def build_html_v50(layers: dict[str, pd.DataFrame], run_date: str, health: dict[str, int]) -> str:
    action, core, watch, context = (layers[k] for k in ["action", "core", "watch", "context"])
    core_display = core.head(5)
    watch = sort_by_country_and_publish_date(watch)
    lines = conclusion_lines(layers, health)
    counter = summary_counter(layers, health)
    def empty(k): return f"<div class='empty'>{esc(empty_message(k))}</div>"
    core_html = []
    action_html = []
    for _, r in action.iterrows():
        a = analysis_record(r)
        source = a["official_url"] or s(r.get("URL"))
        action_html.append(f"""<div class='card'><div><span class='badge direct'>직접 영향·즉시 조치</span></div>
        <h3><a href='{esc(source)}'>{esc(r.get('Headline'))}</a></h3>
        <p><b>영향 법인·거래</b><br>{esc(a['impact'])}</p><p><b>실행조치</b><br>{esc(a['action'])}</p></div>""")
    for _, r in core_display.iterrows():
        a = analysis_record(r)
        is_direct = s(r.get("ReportSection")).upper() == "ACTION_QUEUE"
        direct_badge = "<span class='badge direct'>직접 영향·즉시 조치</span>" if is_direct else ""
        evidence_badge = f"<span class='badge {a['evidence'].lower()}'>{esc(a['evidence'])}</span>"
        source = a["official_url"] or s(r.get("URL"))
        source_label = "공식 원문" if a["official_url"] else "근거 기사"
        core_html.append(f"""<div class='card'>
        <div>{direct_badge}{evidence_badge}</div>
        <h3><a href='{esc(source)}'>{esc(r.get('Headline'))}</a></h3>
        <p class='meta'>원본 게시일 {esc(row_publication_date(r))} · {esc(r.get('Country'))} · {esc(r.get('Agency') or r.get('Source'))} · <a href='{esc(source)}'>{source_label}</a></p>
        <p><b>무엇이 바뀌었나</b><br>{esc(a['changed'])}</p>
        <div class='facts'><div><b>단계</b><br>{esc(a['stage'])}</div><div><b>시행·적용일</b><br>{esc(a['effective'])}</div><div><b>대상 품목</b><br>{esc(a['product'])}</div><div><b>HS</b><br>{esc(a['hs'])}</div></div>
        <p><b>삼성전자 영향</b><br>{esc(a['impact'])}</p>
        <p><b>권고 조치</b><br>{esc(a['action'])}</p>
        <p class='verify'><b>미확인 사항</b> {esc(a['missing'])}</p></div>""")
    def table(frame, cols):
        heads = "".join(f"<th>{esc(h)}</th>" for h, _ in cols)
        body = []
        for _, r in frame.iterrows():
            cells=[]
            for h,c in cols:
                val = concise(r.get(c), 115)
                if c == "Headline": val=f"<a href='{esc(r.get('URL'))}'>{esc(val)}</a>"
                else: val=esc(val)
                cells.append(f"<td>{val}</td>")
            body.append("<tr>"+"".join(cells)+"</tr>")
        return f"<table><tr>{heads}</tr>{''.join(body)}</table>"
    for frame in (watch, context):
        if not frame.empty:
            frame["_Display Publish Date"] = frame.apply(row_publication_date, axis=1)
    for frame in (watch, context):
        if not frame.empty:
            frame["_Evidence Status"] = frame.apply(evidence_status, axis=1)
            frame["_One Line"] = frame.apply(lambda r: concise(first_known(r, "WhatChanged", "Summary"), 135), axis=1)
            frame["_Samsung Relevance"] = frame.apply(lambda r: concise(first_known(r, "SamsungImpactPath", "AI Analysis"), 135), axis=1)
            frame["_Verify"] = frame.apply(lambda r: concise(first_known(r, "VerificationNeeded", "Missing Facts"), 110), axis=1)
    watch_table = table(watch, [("국가/권역","Country"),("원문 게시일","_Display Publish Date"),("근거","_Evidence Status"),("정책 신호","Headline"),("변화 요약","_One Line"),("삼성 관련성","_Samsung Relevance"),("추가 확인","_Verify")]) if len(watch) else empty("watch")
    context_table = table(context, [("국가/권역","Country"),("원문 게시일","_Display Publish Date"),("정책유형","Issue"),("근거","_Evidence Status"),("정책 동향","Headline"),("변화 요약","_One Line")]) if len(context) else empty("context")
    return f"""<!doctype html><html><head><meta charset='utf-8'><style>
body{{font-family:'SamsungOne-400','SamsungOne',Arial,'Malgun Gothic',sans-serif;color:#172033;max-width:1040px;margin:auto;padding:24px;background:#f5f7fb}}header,.section{{background:#fff;border-radius:12px;padding:22px;margin-bottom:14px}}h1{{margin:0;color:#123b70;font-size:16pt}}h2{{color:#123b70;font-size:14pt}}h3{{margin:10px 0 6px;font-size:16px}}a{{color:#1457a6}}.lead{{font-size:16px;line-height:1.7;border-left:5px solid #1d63b7;padding:12px 16px;background:#eef5ff}}.summary-counter{{font-size:11px;color:#7a828c;line-height:1.55;margin:9px 0 0 16px}}.card{{border:1px solid #dbe4ef;border-radius:10px;padding:16px;margin:12px 0;box-shadow:0 2px 8px rgba(27,55,90,.05)}}.badge{{display:inline-block;margin-right:6px;padding:3px 8px;border-radius:10px;background:#eef1f5;color:#445064;font-size:11px;font-weight:bold}}.badge.verified{{background:#e5f5eb;color:#176b3a}}.badge.supported{{background:#fff2cf;color:#805b00}}.badge.pending{{background:#f4e8e8;color:#8b3434}}.badge.direct{{background:#dcecff;color:#0d4f96}}.facts{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px;margin:10px 0}}.facts div{{background:#f6f8fb;border-radius:7px;padding:9px;font-size:12px}}.meta{{font-size:12px;color:#687386}}.verify{{font-size:12px;color:#6e4c00;background:#fff9e8;padding:8px;border-radius:6px}}table{{width:100%;border-collapse:collapse}}th,td{{padding:8px;border-bottom:1px solid #e4e8ef;text-align:left;font-size:12px;vertical-align:top}}th{{background:#f4f7fb;color:#33455d}}.empty{{padding:16px;background:#f7f8fa;color:#53606f}}@media(max-width:760px){{.facts{{grid-template-columns:repeat(2,minmax(0,1fr))}}}}
</style></head><body><header><h1>[GTI Radar] Global Trade Intelligence</h1><p>{run_date} | Samsung Electronics Customs Executive Brief</p></header>
<section class='section'><h2>1. 요약</h2><div class='lead'>{'<br>'.join(esc(x) for x in lines)}</div><p class='summary-counter'>{esc(counter)}</p></section>
<section class='section'><h2>2. Samsung Action Queue ({len(action)}건)</h2>{''.join(action_html) if action_html else empty('action')}</section>
<section class='section'><h2>3. 핵심 정책 분석 ({len(core_display)}건)</h2>{''.join(core_html) if core_html else empty('core')}</section>
<section class='section'><h2>4. Samsung Customs Watch ({len(watch)}건)</h2>{watch_table}</section>
<section class='section'><h2>5. Global Context Radar ({len(context)}건)</h2>{context_table}</section>
<section class='section'><h2>6. 수집·검증 상태</h2><table><tr><th>OK_NEW</th><th>NO_NEW</th><th>PARSE_ZERO</th><th>FAIL</th></tr><tr><td>{health['OK_NEW']}건</td><td>{health['NO_NEW']}건</td><td>{health['PARSE_ZERO']}건</td><td>{health['FAIL']}건</td></tr></table><p class='meta'>공식 원문 미확인 {health['OFFICIAL_PENDING']}건 · 0건과 수집 실패를 구분합니다. 상세 분석·미확인 사항은 첨부 Excel에 보관합니다. Engine {ENGINE_VERSION} · Contract {CONTRACT_VERSION}</p></section></body></html>"""


def write_xlsx_v50(path: Path, visible: pd.DataFrame, layers: dict[str, pd.DataFrame], health: dict[str, int]) -> None:
    action_rows = layers["action"].head(3).copy()
    core_rows = layers["core"].head(5).copy()
    summary = pd.DataFrame({"Metric": ["Direct Impact","Core Policy","Samsung Watch","Global Context","Total Visible","OK_NEW","NO_NEW","PARSE_ZERO","FAIL","Official Source Pending","Engine","Contract"],
                            "Value": [len(layers['action']),len(layers['core']),len(layers['watch']),len(layers['context']),len(visible),health['OK_NEW'],health['NO_NEW'],health['PARSE_ZERO'],health['FAIL'],health['OFFICIAL_PENDING'],ENGINE_VERSION,CONTRACT_VERSION]})
    brief_rows = []
    for _, r in visible.iterrows():
        a = analysis_record(r)
        brief_rows.append({
            "구분": s(r.get("ReportSection")) or s(r.get("ReportLayer")),
            "원본 게시일": row_publication_date(r), "국가/권역": s(r.get("Country")),
            "정책 신호": s(r.get("Headline")), "근거 상태": a["evidence"],
            "무엇이 바뀌었나": a["changed"], "정책 단계": a["stage"],
            "시행·적용일": a["effective"], "대상 품목": a["product"], "HS": a["hs"],
            "삼성 영향 근거수준": a["impact_level"], "삼성전자 영향": a["impact"], "권고 조치": a["action"],
            "미확인 사항": a["missing"], "공식 원문": a["official_url"], "근거 기사": s(r.get("URL")),
        })
    brief_columns = ["구분", "원본 게시일", "국가/권역", "정책 신호", "근거 상태", "무엇이 바뀌었나",
                     "정책 단계", "시행·적용일", "대상 품목", "HS", "삼성 영향 근거수준", "삼성전자 영향", "권고 조치",
                     "미확인 사항", "공식 원문", "근거 기사"]
    brief = pd.DataFrame(brief_rows, columns=brief_columns)
    coverage_frames = []
    for layer_name in ("action", "core", "watch", "context", "excluded"):
        frame = layers[layer_name].copy()
        if frame.empty:
            continue
        frame["CoverageDisposition"] = layer_name.upper()
        coverage_frames.append(frame)
    coverage = pd.concat(coverage_frames, ignore_index=True, sort=False) if coverage_frames else pd.DataFrame()
    if not coverage.empty:
        keep = [c for c in [
            "CanonicalEventKey", "EventKey", "CoverageDisposition", "OmissionReason",
            "Content Type", "Headline", "Original Publish Date", "Country", "Agency",
            "EvidenceStatus", "PolicyDeltaFlag", "EvidenceGateFlag",
            "SamsungTradeGateFlag", "URL", "OfficialURL", "OfficialSourceURL",
            "SourcePipelines", "SourceRecordCount",
            "AlternateHeadlines", "AlternateURLs",
        ] if c in coverage.columns]
        coverage = coverage[keep]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Executive Summary", index=False)
        brief.to_excel(writer, sheet_name="Executive Brief", index=False)
        action_rows.to_excel(writer, sheet_name="Action Queue", index=False)
        core_rows.to_excel(writer, sheet_name="Core Policy", index=False)
        layers["watch"].to_excel(writer, sheet_name="Samsung Watch", index=False)
        layers["context"].to_excel(writer, sheet_name="Global Context", index=False)
        visible.to_excel(writer, sheet_name="Details", index=False)
        layers["excluded"].to_excel(writer, sheet_name="Excluded", index=False)
        coverage.to_excel(writer, sheet_name="Coverage Audit", index=False)
        health_audit_rows().to_excel(writer, sheet_name="Site Health", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = __import__("openpyxl").styles.Font(bold=True, color="FFFFFF")
                cell.fill = __import__("openpyxl").styles.PatternFill("solid", fgColor="1F4E78")
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(55, max(12, max(len(s(c.value)) for c in col) + 2))
            if ws.title == "Executive Brief":
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        cell.alignment = __import__("openpyxl").styles.Alignment(vertical="top", wrap_text=True)
                    ws.row_dimensions[row[0].row].height = 54


def recipients() -> list[str]:
    found = [x.strip() for x in re.split(r"[;,]", os.getenv("GTI_MAIL_TO", "")) if x.strip()]
    if RECIPIENT_FILE.exists():
        try:
            for value in pd.read_excel(RECIPIENT_FILE).astype(str).to_numpy().ravel():
                if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", value.strip()): found.append(value.strip())
        except Exception: pass
    return list(dict.fromkeys(x.lower() for x in found))


def send_mail(body: str, xlsx: Path, run_date: str) -> None:
    to = recipients()
    if not to: raise RuntimeError("MAIL RECIPIENT MISSING: GTI_MAIL_TO or 00.xlsx")
    if not SMTP_USER or not SMTP_PASS: raise RuntimeError("SMTP CREDENTIAL MISSING")
    msg = EmailMessage()
    msg["Subject"] = f"[GTI Radar] Global Trade Intelligence({run_date})"
    msg["From"] = formataddr(("GTI Radar", SMTP_USER)); msg["To"] = ", ".join(to)
    msg.set_content("GTI Radar HTML report and XLSX are attached."); msg.add_alternative(body, subtype="html")
    msg.add_attachment(xlsx.read_bytes(), maintype="application", subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=xlsx.name)
    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, context=ssl.create_default_context(), timeout=30) as server:
        server.login(SMTP_USER, SMTP_PASS); server.send_message(msg)
    print(f"[MAIL SENT] {len(to)} recipients")


def main() -> int:
    ap = argparse.ArgumentParser(); ap.add_argument("--preview", action="store_true"); ap.add_argument("--no-email", action="store_true"); ap.add_argument("--date")
    ap.add_argument("--regulation-input", default=str(REG_FILE)); ap.add_argument("--news-input", default=str(NEWS_FILE)); ap.add_argument("--output-dir", default=str(OUT_DIR))
    args = ap.parse_args()
    # GitHub-hosted Windows runners use UTC.  datetime.now() is naive there
    # and was previously misread as KST, shifting the report window back one
    # extra day and marking all valid prior-KST-day rows as stale.
    now = kst_now()
    run_date = args.date or now.strftime("%Y-%m-%d")
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = f"[GTI Radar] Global Trade Intelligence({run_date})"
    html_path = output_dir / f"{stem}.html"
    xlsx_path = output_dir / f"{stem}.xlsx"
    same_day_rerun = not args.preview and (html_path.exists() or xlsx_path.exists())
    print(f"[INFO] GTI STEP5 {ENGINE_VERSION} START")
    news = load_news_union(Path(args.news_input))
    reg = load_regulation_union(Path(args.regulation_input))
    news, stale_news = within_24h(news, now)
    # Keep STEP4 exclusions until STEP5 classification. This permits the
    # narrow substantive-customs rescue rule while preserving genuine
    # administrative exclusions in the Excluded audit sheet.
    input_news_count = len(news)
    reg, stale_reg = within_24h(reg, now)
    stale = pd.concat([stale_news, stale_reg], ignore_index=True, sort=False)
    frames = [x for x in (reg, news) if not x.empty]
    rows = pd.concat(frames, ignore_index=True, sort=False) if frames else pd.DataFrame()
    if not rows.empty:
        rows["Original Publish Date"] = rows.apply(row_publication_date, axis=1)
        if "ExecutiveScore" not in rows:
            rows["ExecutiveScore"] = pd.to_numeric(rows.get("Importance Score", 0), errors="coerce").fillna(0)
        # Do not deduplicate on the upstream EventKey.  A stale or overly broad
        # AI key can merge unrelated events and create a silent omission.  The
        # canonical evidence-aware collapse in classify_report_layers is the
        # single authoritative deduplication step.
        rows = rows.sort_values("ExecutiveScore", ascending=False, kind="stable")
    old = pd.DataFrame() if args.preview else read_excel_safe(CUM_FILE)
    if same_day_rerun:
        historical_removed = 0
        print(f"[STEP5 RERUN] existing {run_date} output detected; same-day history suppression bypassed")
    else:
        rows, historical_removed = remove_history(rows, old)
    rows = rows.reset_index(drop=True)
    if not rows.empty:
        summary_ok = rows.apply(lambda r: has_substantive_text(r.get("Summary"), r.get("Headline")), axis=1)
        analysis_ok = rows.apply(lambda r: has_substantive_text(r.get("AI Analysis"), r.get("Headline")), axis=1)
        quality_ok = summary_ok & analysis_ok
        low_quality = rows.loc[~quality_ok].copy()
        if not low_quality.empty:
            print(f"[STEP5 CONTENT GUARD] excluded_title_only={len(low_quality)}")
        rows = rows.loc[quality_ok].reset_index(drop=True)
    visible, layers = classify_report_layers(rows)
    validate_final_contract(visible, layers)
    health = health_summary()
    # "공식 원문 미확인" means every visible policy signal that has not yet
    # passed the exact official-document contract, including MEDIA_ONLY rows.
    # The previous implementation counted only official listings and therefore
    # displayed zero even when every visible row was media-only.
    health["OFFICIAL_PENDING"] = int(
        sum(not _official_evidence(r) for _, r in visible.iterrows())
    ) if not visible.empty else 0
    print(f"[STEP5 CONTRACT] news_input={input_news_count} / classified={len(news)} / excluded={len(layers['excluded'])} / stale={len(stale)}")
    print(f"[STEP5 LIVE NOVELTY] removed={historical_removed} / report={len(visible)} / forced_fill=0")
    body = build_html_v50(layers, run_date, health); html_path.write_text(body, encoding="utf-8"); write_xlsx_v50(xlsx_path, visible, layers, health)
    if not args.preview:
        cumulative = pd.concat([old, visible], ignore_index=True, sort=False)
        if not cumulative.empty: cumulative = cumulative.drop_duplicates(["EventKey"], keep="last")
        cumulative.to_excel(CUM_FILE, index=False)
    if not args.preview and not args.no_email: send_mail(body, xlsx_path, run_date)
    else: print("[MAIL SKIP] preview/no-email")
    print(f"[DONE] HTML: {html_path}"); print(f"[DONE] XLSX: {xlsx_path}")
    print(f"[ROWS] total={len(visible)}, action_queue={len(layers['action'])}, core_policy={len(layers['core'])}, samsung_watch={len(layers['watch'])}, global_context={len(layers['context'])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
