"""
판매량·매출 추정 및 트렌드 계산.

추정 방식: 리뷰 기반 (아이템스카우트·셀러툴 등 국내 분석 서비스와 동일)
- 리뷰율 2% 가정 → 계수 50 (config.CONVERSION_FACTOR)
- 주의: 포토리뷰 이벤트 운영 시 과소 추정 가능
"""
from datetime import datetime, timedelta
import config


def estimate_monthly_sales(current_review, prev_review, days_elapsed, factor=None):
    """
    리뷰 증가량 기반 월 판매량 추정.

    Args:
        current_review: 최신 리뷰 수
        prev_review: 이전 리뷰 수
        days_elapsed: 경과 일수
        factor: 전환 계수 (None이면 config.CONVERSION_FACTOR 사용)

    Returns:
        int 또는 None
    """
    if factor is None:
        factor = config.CONVERSION_FACTOR
    if current_review is None or prev_review is None or days_elapsed <= 0:
        return None

    review_increase = max(0, current_review - prev_review)
    daily_rate = review_increase / days_elapsed
    monthly_estimated = daily_rate * 30 * factor
    return round(monthly_estimated)


def estimate_monthly_revenue(estimated_sales, price):
    """
    예상 월 매출 = 예상 월 판매량 × 판매가.

    Returns:
        int 또는 None
    """
    if estimated_sales is None or price is None or price <= 0:
        return None
    return round(estimated_sales * price)


def calculate_trend(snapshots):
    """
    스냅샷 히스토리에서 주간 트렌드 계산.

    Args:
        snapshots: list of {timestamp(ISO), review_count, price, rank, ...}

    Returns:
        dict: {review_growth_weekly, price_change_pct, rank_change}
        데이터 부족 시 각 값은 None.
    """
    result = {
        "review_growth_weekly": None,
        "price_change_pct": None,
        "rank_change": None,
    }

    if len(snapshots) < 2:
        return result

    latest = snapshots[-1]
    now = _parse_ts(latest.get("timestamp"))
    if not now:
        return result

    week_ago = now - timedelta(days=7)
    ref = None
    for snap in reversed(snapshots[:-1]):
        snap_time = _parse_ts(snap.get("timestamp"))
        if snap_time and snap_time <= week_ago:
            ref = snap
            break
    if ref is None:
        ref = snapshots[0]

    ref_time = _parse_ts(ref.get("timestamp"))
    if not ref_time:
        return result

    days_diff = max(0.1, (now - ref_time).total_seconds() / 86400)

    # 주간 리뷰 증가
    r_curr = latest.get("review_count")
    r_prev = ref.get("review_count")
    if r_curr is not None and r_prev is not None:
        daily_growth = (r_curr - r_prev) / days_diff
        result["review_growth_weekly"] = round(daily_growth * 7)

    # 가격 변화율
    p_curr = latest.get("price")
    p_prev = ref.get("price")
    if p_curr and p_prev and p_prev > 0:
        result["price_change_pct"] = round((p_curr - p_prev) / p_prev * 100, 1)

    # 순위 변화 (양수 = 순위 상승)
    rank_curr = latest.get("rank")
    rank_prev = ref.get("rank")
    if rank_curr is not None and rank_prev is not None:
        result["rank_change"] = rank_prev - rank_curr

    return result


def _parse_ts(ts_str):
    if not ts_str:
        return None
    try:
        return datetime.fromisoformat(ts_str)
    except (ValueError, TypeError):
        return None
