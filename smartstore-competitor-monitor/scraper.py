"""
네이버 스마트스토어 스크레이퍼.
URL 직접 지정, 스토어 상품 목록 수집, 검색 순위 확인을 담당.
"""
import re
import json
import time
import requests
from bs4 import BeautifulSoup
import config

_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Referer": "https://smartstore.naver.com/",
}


def _get(url, timeout=15):
    time.sleep(config.REQUEST_DELAY_SECONDS)
    resp = requests.get(url, headers=_HEADERS, timeout=timeout)
    resp.raise_for_status()
    return resp


# ---------------------------------------------------------------------------
# 상품 상세 정보
# ---------------------------------------------------------------------------

def get_product_details(url):
    """
    스마트스토어 상품 페이지에서 데이터 추출.

    Returns:
        dict: {url, title, price, rating, review_count, sales_text,
               wishlist_count, store_name, error}
    """
    result = {
        "url": url,
        "title": None,
        "price": None,
        "rating": None,
        "review_count": None,
        "sales_text": None,
        "wishlist_count": None,
        "store_name": _store_from_url(url),
        "error": None,
    }

    try:
        resp = _get(url)
        soup = BeautifulSoup(resp.text, "html.parser")

        # 1) __NEXT_DATA__ (Next.js)
        tag = soup.find("script", {"id": "__NEXT_DATA__"})
        if tag:
            try:
                parsed = _from_next_data(json.loads(tag.string))
                if parsed:
                    result.update({k: v for k, v in parsed.items() if v is not None})
            except Exception:
                pass

        # 2) JSON-LD structured data
        if not result.get("price"):
            for tag in soup.find_all("script", {"type": "application/ld+json"}):
                try:
                    parsed = _from_ld_json(json.loads(tag.string))
                    if parsed:
                        result.update({k: v for k, v in parsed.items() if v is not None})
                        break
                except Exception:
                    pass

        # 3) HTML fallback
        _html_fallback(soup, result)

    except requests.exceptions.RequestException as e:
        result["error"] = str(e)
    except Exception as e:
        result["error"] = str(e)

    return result


def _from_next_data(data):
    try:
        page_props = data.get("props", {}).get("pageProps", {})
        initial = page_props.get("initialState", {})

        product_node = (
            initial.get("product", {}).get("A", {})
            or page_props.get("product", {})
        )
        if not product_node:
            return None

        detail = product_node.get("productDetail", {}) or {}
        channel = product_node.get("channel", {}) or {}
        review_info = product_node.get("productReviewInfo", {}) or {}
        option = product_node.get("productOption", {}) or {}

        price = _safe_int(
            detail.get("salePrice")
            or option.get("price")
            or detail.get("consumerPrice")
        )
        review_count = _safe_int(
            review_info.get("totalReviewCount")
        )
        rating_raw = review_info.get("averageReviewScore")
        rating = round(float(rating_raw), 1) if rating_raw else None

        return {
            "title": detail.get("productName"),
            "price": price,
            "rating": rating,
            "review_count": review_count,
            "store_name": channel.get("channelName"),
        }
    except Exception:
        return None


def _from_ld_json(data):
    if isinstance(data, list):
        for item in data:
            result = _from_ld_json(item)
            if result:
                return result
        return None

    if not isinstance(data, dict):
        return None

    if data.get("@type") not in ("Product", "product"):
        return None

    offers = data.get("offers", {})
    if isinstance(offers, list):
        offers = offers[0] if offers else {}

    price = None
    if isinstance(offers, dict):
        raw = offers.get("price") or offers.get("lowPrice")
        price = _safe_int(str(raw).replace(",", "")) if raw else None

    agg = data.get("aggregateRating", {}) or {}
    rating = None
    if agg.get("ratingValue"):
        try:
            rating = round(float(agg["ratingValue"]), 1)
        except (ValueError, TypeError):
            pass

    review_count = _safe_int(
        agg.get("reviewCount") or agg.get("ratingCount")
    )

    return {
        "title": data.get("name"),
        "price": price,
        "rating": rating,
        "review_count": review_count,
    }


def _html_fallback(soup, result):
    text = soup.get_text(" ", strip=True)

    if not result.get("price"):
        for sel in ["._1LY7DqCnwR", "[class*='discountedPrice']", "[class*='price']"]:
            el = soup.select_one(sel)
            if el:
                digits = re.sub(r"[^\d]", "", el.get_text())
                if 3 < len(digits) < 9:
                    result["price"] = _safe_int(digits)
                    break

    if not result.get("review_count"):
        for pattern in [r"리뷰\s*([\d,]+)", r"후기\s*([\d,]+)"]:
            m = re.search(pattern, text)
            if m:
                result["review_count"] = _safe_int(m.group(1))
                break

    if not result.get("sales_text"):
        m = re.search(r"([\d,]+)\s*개?\s*판매", text)
        if m:
            result["sales_text"] = m.group(0).strip()

    if not result.get("title"):
        og = soup.find("meta", property="og:title")
        if og:
            result["title"] = og.get("content", "").strip()

    if not result.get("rating"):
        m = re.search(r"평점\s*([\d.]+)", text)
        if m:
            try:
                result["rating"] = float(m.group(1))
            except ValueError:
                pass


# ---------------------------------------------------------------------------
# 검색 순위
# ---------------------------------------------------------------------------

def get_search_rank(keyword, target_store=None, target_product_id=None, max_pages=3):
    """
    네이버 쇼핑 검색에서 특정 스토어/상품의 순위를 반환.

    Args:
        keyword: 검색 키워드
        target_store: 찾을 스토어명 (mallName)
        target_product_id: 찾을 상품 ID
        max_pages: 최대 검색 페이지 수 (40개/페이지)

    Returns:
        dict {rank, product} 또는 None (max_pages 내 미발견)
    """
    base = "https://search.shopping.naver.com/search/all"
    page_size = 40

    for page in range(1, max_pages + 1):
        url = (
            f"{base}?query={requests.utils.quote(keyword)}"
            f"&pagingIndex={page}&pagingSize={page_size}&sort=rel"
        )
        try:
            resp = _get(url)
            soup = BeautifulSoup(resp.text, "html.parser")

            tag = soup.find("script", {"id": "__NEXT_DATA__"})
            if tag:
                products = _search_products_from_next(json.loads(tag.string))
                for i, product in enumerate(products):
                    rank = (page - 1) * page_size + i + 1
                    mall = (product.get("mallName") or product.get("storeName") or "").lower()
                    pid = str(product.get("productId") or product.get("id") or "")
                    if target_store and mall == target_store.lower():
                        return {"rank": rank, "product": product}
                    if target_product_id and pid == str(target_product_id):
                        return {"rank": rank, "product": product}

        except Exception as e:
            print(f"[순위 검색 오류] {keyword} p{page}: {e}")
            break

    return None


def _search_products_from_next(data):
    try:
        state = data.get("props", {}).get("pageProps", {}).get("initialState", {})
        return (
            state.get("search", {}).get("products", {}).get("list", [])
            or state.get("products", {}).get("list", [])
            or []
        )
    except Exception:
        return []


# ---------------------------------------------------------------------------
# 스토어 상품 목록
# ---------------------------------------------------------------------------

def get_store_products(store_id, max_products=20):
    """
    스마트스토어의 전체 상품 URL 목록 반환.

    Returns:
        list of str (product URLs)
    """
    url = f"https://smartstore.naver.com/{store_id}/category/ALL"
    urls = []

    try:
        resp = _get(url)
        soup = BeautifulSoup(resp.text, "html.parser")

        seen = set()
        for link in soup.find_all("a", href=re.compile(r"/products/\d+")):
            href = link.get("href", "")
            if href.startswith("/"):
                full = f"https://smartstore.naver.com{href}"
            else:
                full = href
            # Strip query strings
            full = full.split("?")[0]
            if full not in seen:
                seen.add(full)
                urls.append(full)
                if len(urls) >= max_products:
                    break

    except Exception as e:
        print(f"[스토어 상품 수집 오류] {store_id}: {e}")

    return urls


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _store_from_url(url):
    m = re.search(r"smartstore\.naver\.com/([^/?#]+)", url or "")
    return m.group(1) if m else None


def _safe_int(value):
    if value is None:
        return None
    try:
        return int(str(value).replace(",", "").strip())
    except (ValueError, TypeError):
        return None
