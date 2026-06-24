"""
메인 실행 스크립트.

사용법:
  python monitor.py --once          1회 즉시 실행
  python monitor.py --interval 6   6시간마다 반복
  python monitor.py --setup         Windows Task Scheduler 등록 안내 출력
"""
import argparse
import json
import os
import sys
import time
from datetime import datetime

import config
import naver_api
import scraper
import analyzer
import reporter

_HISTORY_FILE = "경쟁사_히스토리.json"


# ---------------------------------------------------------------------------
# History I/O
# ---------------------------------------------------------------------------

def _history_path():
    return os.path.join(config.OUTPUT_DIR, _HISTORY_FILE)


def load_history():
    path = _history_path()
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_history(history):
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    with open(_history_path(), "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Data collection
# ---------------------------------------------------------------------------

def collect_all():
    """config.COMPETITORS에 정의된 모든 경쟁사 데이터를 수집."""
    products = []
    timestamp = datetime.now().isoformat()

    for comp in config.COMPETITORS:
        ctype = comp.get("type")

        if ctype == "url":
            label = comp.get("label") or comp["url"][:60]
            print(f"  [URL] {label}")
            p = scraper.get_product_details(comp["url"])
            p.update({"source_type": "url", "source_label": comp.get("label", ""), "timestamp": timestamp})
            if p.get("error"):
                print(f"         오류: {p['error']}")
            products.append(p)

        elif ctype == "keyword":
            keyword = comp["keyword"]
            top_n = comp.get("top_n", 5)
            print(f"  [키워드] '{keyword}' 상위 {top_n}개")

            if naver_api.is_configured():
                api_results = naver_api.search_products(keyword, display=top_n)
                for r in api_results[:top_n]:
                    products.append({
                        "url": r["link"],
                        "title": r["title"],
                        "price": r["price_low"],
                        "review_count": r["review_count"],
                        "store_name": r["store"],
                        "rating": None,
                        "sales_text": None,
                        "wishlist_count": None,
                        "rank": r["rank"],
                        "source_type": "keyword",
                        "source_keyword": keyword,
                        "timestamp": timestamp,
                        "error": None,
                    })
                print(f"         API로 {len(api_results[:top_n])}개 수집")
            else:
                print("         ⚠️  API 키 미설정 → 키워드 검색 건너뜀 (config.py에 API 키 입력 필요)")

        elif ctype == "store":
            store_id = comp["store_id"]
            max_p = comp.get("max_products", 10)
            print(f"  [스토어] {store_id} (최대 {max_p}개)")
            urls = scraper.get_store_products(store_id, max_products=max_p)
            print(f"         상품 URL {len(urls)}개 발견")
            for url in urls:
                p = scraper.get_product_details(url)
                p.update({"source_type": "store", "source_store": store_id, "timestamp": timestamp})
                if p.get("error"):
                    print(f"         오류({url[:40]}...): {p['error']}")
                products.append(p)

        else:
            print(f"  ⚠️  알 수 없는 type: {ctype}")

    return products


# ---------------------------------------------------------------------------
# History update
# ---------------------------------------------------------------------------

def update_history(history, products):
    for p in products:
        key = p.get("url") or f"{p.get('source_keyword')}:{p.get('rank')}"
        if not key:
            continue

        snap = {
            "timestamp": p["timestamp"],
            "title": p.get("title"),
            "store_name": p.get("store_name"),
            "price": p.get("price"),
            "review_count": p.get("review_count"),
            "rating": p.get("rating"),
            "rank": p.get("rank"),
        }

        if key not in history:
            history[key] = []
        history[key].append(snap)

        # 최대 360개 유지 (6시간 주기 × 60일)
        if len(history[key]) > 360:
            history[key] = history[key][-360:]

    return history


# ---------------------------------------------------------------------------
# Analysis
# ---------------------------------------------------------------------------

def enrich_with_estimates(products, history):
    for p in products:
        key = p.get("url") or f"{p.get('source_keyword')}:{p.get('rank')}"
        snaps = history.get(key, [])

        p["trend"] = analyzer.calculate_trend(snaps)

        # 최소 1시간(0.04일) 이상 이전 스냅샷을 기준으로 추정
        # 스냅샷이 너무 가깝면(같은 세션) 더 오래된 것을 찾아 사용
        curr_snap = snaps[-1] if snaps else None
        ref_snap = None
        if curr_snap and len(snaps) >= 2:
            try:
                curr_dt = datetime.fromisoformat(curr_snap["timestamp"])
                for snap in reversed(snaps[:-1]):
                    snap_dt = datetime.fromisoformat(snap["timestamp"])
                    if (curr_dt - snap_dt).total_seconds() >= 3600:  # 최소 1시간
                        ref_snap = snap
                        break
            except Exception:
                pass

        if ref_snap and curr_snap:
            try:
                curr_dt = datetime.fromisoformat(curr_snap["timestamp"])
                ref_dt = datetime.fromisoformat(ref_snap["timestamp"])
                days = max(0.1, (curr_dt - ref_dt).total_seconds() / 86400)
            except Exception:
                days = 0
            p["estimated_monthly_sales"] = analyzer.estimate_monthly_sales(
                curr_snap.get("review_count"), ref_snap.get("review_count"), days
            )
            p["estimated_monthly_revenue"] = analyzer.estimate_monthly_revenue(
                p["estimated_monthly_sales"], p.get("price")
            )
        else:
            p["estimated_monthly_sales"] = None
            p["estimated_monthly_revenue"] = None
            p.setdefault("_note", "예상 판매량: 1시간 이상 간격으로 2회 수집 후 계산 가능")


# ---------------------------------------------------------------------------
# Main cycle
# ---------------------------------------------------------------------------

def run_once():
    if not config.COMPETITORS:
        print("\n[설정 필요] config.py에 COMPETITORS가 비어 있습니다.")
        print("  예시:")
        print('  {"type": "url", "label": "경쟁사A", "url": "https://smartstore.naver.com/shop/products/123"}')
        return

    sep = "=" * 55
    print(f"\n{sep}")
    print(f" 경쟁사 모니터링 시작: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(sep)

    history = load_history()
    total_snaps = sum(len(v) for v in history.values())
    print(f"[히스토리] {len(history)}개 상품 / {total_snaps}개 스냅샷 로드")

    print("\n[1/3] 데이터 수집")
    products = collect_all()
    success = sum(1 for p in products if not p.get("error"))
    fail = len(products) - success
    print(f"      완료: {success}개 성공 / {fail}개 오류")

    history = update_history(history, products)
    save_history(history)
    print(f"\n[2/3] 히스토리 저장 ({_HISTORY_FILE})")

    print("\n[3/3] 성적 분석 및 보고서 생성")
    enrich_with_estimates(products, history)
    path = reporter.generate_report(products, history)
    print(f"\n보고서: {path}")
    print(sep + "\n")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="네이버 스마트스토어 경쟁사 모니터링",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
예시:
  python monitor.py --once            한 번 즉시 실행
  python monitor.py --interval 6     6시간마다 자동 반복
  python monitor.py --setup           Windows 작업 스케줄러 등록 안내
        """,
    )
    parser.add_argument("--once", action="store_true", help="1회 즉시 실행")
    parser.add_argument("--interval", type=int, metavar="HOURS", help="N시간마다 반복 실행")
    parser.add_argument("--setup", action="store_true", help="Windows Task Scheduler 등록 안내")
    args = parser.parse_args()

    if args.setup:
        _print_scheduler_guide()
        return

    if args.interval:
        config.MONITOR_INTERVAL_HOURS = args.interval

    if args.once or not args.interval:
        run_once()
        return

    # 주기 실행
    try:
        import schedule
        _has_schedule = True
    except ImportError:
        _has_schedule = False

    if _has_schedule:
        schedule.every(config.MONITOR_INTERVAL_HOURS).hours.do(run_once)
        print(f"스케줄러 시작: {config.MONITOR_INTERVAL_HOURS}시간마다 실행 (Ctrl+C로 중지)")
        run_once()
        while True:
            schedule.run_pending()
            time.sleep(60)
    else:
        interval_sec = config.MONITOR_INTERVAL_HOURS * 3600
        print(f"스케줄러 시작: {config.MONITOR_INTERVAL_HOURS}시간마다 실행 (Ctrl+C로 중지)")
        while True:
            run_once()
            next_run = datetime.now().strftime("%Y-%m-%d %H:%M")
            print(f"다음 실행까지 {config.MONITOR_INTERVAL_HOURS}시간 대기... (현재: {next_run})")
            time.sleep(interval_sec)


def _print_scheduler_guide():
    py = sys.executable
    script = os.path.abspath("monitor.py")
    hours = config.MONITOR_INTERVAL_HOURS
    print(f"""
Windows 작업 스케줄러 등록 안내
================================
Python 경로 : {py}
스크립트    : {script}
실행 주기   : {hours}시간마다

방법 1 — 작업 스케줄러 GUI
  1. Win + R → taskschd.msc
  2. [작업 만들기] 클릭
  3. [일반]: 이름 = 경쟁사모니터링
  4. [트리거]: [새로 만들기] → 매일, {hours}시간 간격으로 반복
  5. [동작]: [새로 만들기]
       프로그램/스크립트: {py}
       인수:              "{script}" --once

방법 2 — PowerShell 한 줄 등록
  $a = New-ScheduledTaskAction -Execute '{py}' -Argument '"{script}" --once'
  $t = New-ScheduledTaskTrigger -RepetitionInterval (New-TimeSpan -Hours {hours}) -Once -At (Get-Date)
  Register-ScheduledTask -Action $a -Trigger $t -TaskName '경쟁사모니터링'
""")


if __name__ == "__main__":
    main()
