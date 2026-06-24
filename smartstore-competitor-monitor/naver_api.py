"""
네이버 쇼핑 공식 API 래퍼.
API 키가 없으면 is_configured()가 False를 반환 → scraper.py로 폴백.
"""
import requests
from bs4 import BeautifulSoup
import config

_API_URL = "https://openapi.naver.com/v1/search/shop.json"


def is_configured():
    return bool(config.NAVER_CLIENT_ID and config.NAVER_CLIENT_SECRET)


def search_products(keyword, display=20, sort="sim"):
    """
    네이버 쇼핑 API로 키워드 검색.

    Args:
        keyword: 검색어
        display: 결과 수 (최대 100)
        sort: sim(관련도순) | date(최신순) | asc(가격낮은순) | dsc(가격높은순)

    Returns:
        list of dict: [{rank, title, price_low, price_high, store, review_count,
                        link, product_id, category}]
        API 미설정 또는 오류 시 빈 리스트 반환.
    """
    if not is_configured():
        return []

    headers = {
        "X-Naver-Client-Id": config.NAVER_CLIENT_ID,
        "X-Naver-Client-Secret": config.NAVER_CLIENT_SECRET,
    }
    params = {
        "query": keyword,
        "display": min(int(display), 100),
        "sort": sort,
    }

    try:
        response = requests.get(_API_URL, headers=headers, params=params, timeout=10)
        response.raise_for_status()
        data = response.json()

        products = []
        for i, item in enumerate(data.get("items", [])):
            title = BeautifulSoup(item.get("title", ""), "html.parser").get_text()
            low_price = item.get("lprice", "0") or "0"
            high_price = item.get("hprice", "0") or item.get("lprice", "0") or "0"
            review_count = item.get("reviewCount", "0") or "0"

            products.append({
                "rank": i + 1,
                "title": title,
                "price_low": _safe_int(low_price),
                "price_high": _safe_int(high_price),
                "store": item.get("mallName", ""),
                "review_count": _safe_int(review_count),
                "link": item.get("link", ""),
                "product_id": item.get("productId", ""),
                "category": item.get("category1", ""),
            })

        return products

    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 401:
            print("[API 오류] 인증 실패 — CLIENT_ID/SECRET을 확인하세요.")
        elif e.response.status_code == 429:
            print("[API 오류] 일일 호출 한도 초과 (25,000회/day)")
        else:
            print(f"[API 오류] {e}")
        return []

    except Exception as e:
        print(f"[API 오류] {keyword}: {e}")
        return []


def _safe_int(value):
    try:
        return int(str(value).replace(",", ""))
    except (ValueError, TypeError):
        return None
