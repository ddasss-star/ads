import os

# =============================================================================
# 네이버 쇼핑 API 키 (선택)
# 발급: https://developers.naver.com → 애플리케이션 등록 → 검색 > 쇼핑 선택
# 하루 25,000회 무료 (6시간 주기 × 경쟁사 50개 = 200회/day → 한도의 0.8%)
# 미입력 시 스크레이핑 전용 모드로 동작 (URL 타입만 지원)
# =============================================================================
NAVER_CLIENT_ID = os.environ.get("NAVER_CLIENT_ID", "")
NAVER_CLIENT_SECRET = os.environ.get("NAVER_CLIENT_SECRET", "")

# 모니터링 주기 (시간 단위) — --interval 인자로 덮어쓰기 가능
MONITOR_INTERVAL_HOURS = 6

# 요청 간 딜레이 (초) — 너무 낮으면 네이버 차단 위험
REQUEST_DELAY_SECONDS = 1.5

# 보고서 저장 경로
# Windows: r"C:\Users\Administrator\Desktop"
OUTPUT_DIR = os.environ.get("MONITOR_OUTPUT_DIR", "./output")

# =============================================================================
# 리뷰→판매량 전환 계수
# 원리: 구매자 중 리뷰 작성 비율 ≈ 1/factor
# 기본 50 = 리뷰율 2% 가정 (아이템스카우트·셀러툴 등 국내 분석 서비스 기준)
# 카테고리별 조정 권장:
#   - 의류/잡화: 30~60   (리뷰 이벤트 많음 → 낮게)
#   - 식품/건강: 40~70
#   - 전자제품:  70~120  (리뷰 작성률 낮음 → 높게)
#   - 생활용품:  40~80
# =============================================================================
CONVERSION_FACTOR = 50

# =============================================================================
# 모니터링 대상 경쟁사 목록
#
# type: "url"     → 스마트스토어 상품 URL 직접 지정
# type: "keyword" → 키워드로 네이버 쇼핑 검색 → 상위 top_n개 자동 수집 (API 필요)
# type: "store"   → 스토어 전체 상품 수집 (스크레이핑)
# =============================================================================
COMPETITORS = [
    # 예시: URL 직접 지정
    # {"type": "url", "label": "경쟁사A 대표상품", "url": "https://smartstore.naver.com/someshop/products/12345"},

    # 예시: 키워드 검색 상위 5개 (Naver API 필요)
    # {"type": "keyword", "keyword": "주스메이커", "top_n": 5},

    # 예시: 스토어 전체 상품
    # {"type": "store", "store_id": "competitor_store_name", "max_products": 10},
]
