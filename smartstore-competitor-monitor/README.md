# 네이버 스마트스토어 경쟁사 모니터링

경쟁사의 **가격**과 **예상 성적**(월판매량·월매출·리뷰트렌드·검색순위)을 자동 수집해 Excel 보고서로 저장합니다.

## 설치

```bash
pip install -r requirements.txt
```

## 빠른 시작

### 1. config.py 설정

```python
# config.py

# (선택) 네이버 쇼핑 API 키 — 키워드 검색 사용 시 필요
# 발급: https://developers.naver.com → 애플리케이션 등록 → 쇼핑 검색
NAVER_CLIENT_ID = "여기에_입력"
NAVER_CLIENT_SECRET = "여기에_입력"

# 보고서 저장 경로 (Windows: r"C:\Users\Administrator\Desktop")
OUTPUT_DIR = r"C:\Users\Administrator\Desktop"

# 경쟁사 목록
COMPETITORS = [
    # URL 직접 지정
    {"type": "url", "label": "경쟁사A 대표상품", "url": "https://smartstore.naver.com/shopname/products/12345"},

    # 키워드 검색 상위 5개 (API 키 필요)
    {"type": "keyword", "keyword": "주스메이커", "top_n": 5},

    # 스토어 전체 상품
    {"type": "store", "store_id": "competitor_store_name", "max_products": 10},
]
```

### 2. 실행

```bash
# 1회 즉시 실행
python monitor.py --once

# 6시간마다 자동 반복
python monitor.py --interval 6

# Windows 작업 스케줄러 등록 안내
python monitor.py --setup
```

## 보고서 구성

| 시트 | 내용 |
|------|------|
| 가격현황 | 현재가, 기간 최저/최고가, 가격변화율 |
| 예상성적 | 리뷰 수, 주간 증가, 평점, **예상 월판매량**, **예상 월매출** |
| 검색순위 | 키워드별 경쟁사 순위 및 전회 대비 변화 |
| 히스토리 | 누적 원본 데이터 (최대 60일) |

## 예상 판매량 추정 방식

아이템스카우트·셀러툴 등 국내 분석 서비스와 동일한 방식:

```
예상 월판매량 = 주간 리뷰 증가량 × 전환계수(기본 50) × 4.3
예상 월매출   = 예상 월판매량 × 현재 판매가
```

- 전환계수 50 = 구매자 중 리뷰 작성 비율 2% 가정
- `config.py`의 `CONVERSION_FACTOR`로 카테고리별 조정 가능
- **주의**: 포토리뷰 이벤트 운영 스토어는 과소 추정, 미운영 스토어는 과대 추정 가능

## API 없이 사용

`NAVER_CLIENT_ID`를 비워두면 **스크레이핑 전용 모드**로 동작합니다.  
이 경우 `type: "url"` 방식만 지원됩니다.
