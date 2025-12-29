# 신규 콘텐츠 분석 최종

Steam 게임 신규 콘텐츠 데이터 수집 및 분석 프로젝트

## 📁 폴더 구조

```
신규 콘텐츠 분석 최종/
├── data/                              # 모든 결과 데이터 저장
│   ├── steam_new_releases_*.xlsx      # 월별 매출 게임 데이터
│   ├── steam_nextfest_*.xlsx          # Next Fest 데이터
│   └── steam_*_classified*.xlsx       # 장르 분류/리뷰 분석 완료 데이터
│
├── GT_new_cont_data_craw.py           # [1단계] 월별 매출 등급 게임 수집
├── [0]GT_new_cont_data_craw_출처_5.py # [1단계] Next Fest 게임 수집
├── [1]GT_classification.py            # [2단계] 장르 분류
├── [2]GT_review.py                    # [3단계] 리뷰 키워드 분석
├── [3]GT_reivew_2.py                  # [3단계] 리뷰 키워드 분석 v2
├── [4]GT_reivew_3.py                  # [3단계] 리뷰 키워드 분석 v3
├── incremental_collector.py           # 부족한 데이터 추가 수집
├── _follower_function.py              # 팔로워 데이터 수집 함수
├── start_chrome_debug.ps1             # Chrome 디버그 모드 실행
└── 정제.ipynb                          # 데이터 정제 노트북
```

## 🚀 워크플로우

### 1단계: 데이터 수집

#### 1-1. 월별 매출 등급 게임 수집
```bash
python GT_new_cont_data_craw.py
```
- 출처: `steamstore.com/charts/topnewreleases/`
- 수집 항목: Gold/Silver/Bronze 등급 게임
- 결과: `data/steam_new_releases_YYYY_MM.xlsx`

#### 1-2. Next Fest 게임 수집
```bash
python [0]GT_new_cont_data_craw_출처_5.py
```
- 출처: `store.steampowered.com/sale/nextfestmostplayed`  
- 수집 항목: Most Played 순위 게임
- 결과: `data/steam_nextfest_mostplayed_YYYYMMDD_HHMMSS.xlsx`

### 2단계: 장르 분류 (Claude API)

```bash
python [1]GT_classification.py data/steam_nextfest_mostplayed_20251128.xlsx
```
- 입력: `data/steam_*.xlsx`
- 출력: `data/steam_*_classified.xlsx`
- Claude API로 핵심장르/하위장르 자동 분류

### 3단계: 리뷰 키워드 분석 (Claude API)

```bash
# 긍정 리뷰 분석
python [2]GT_review.py data/steam_nextfest_classified.xlsx 긍정

# 부정 리뷰 분석
python [2]GT_review.py data/steam_nextfest_classified.xlsx 부정
```
- 입력: `data/steam_*_classified.xlsx`
- 출력: `data/steam_*_review_Best.xlsx`, `data/steam_*_review_Worst.xlsx`
- 리뷰를 키워드별로 자동 분류

### 4단계: 리뷰 데이터 정제 ⭐

```bash
python [3]GT_clean_reviews.py data/steam_nextfest_review_Best.xlsx data/steam_nextfest_review_Worst.xlsx
```
- 입력: 3단계에서 생성된 Best/Worst 파일
- 출력: `data/steam_*_긍정리뷰_정제완료.xlsx`, `data/steam_*_부정리뷰_정제완료.xlsx`
- 잘못 분류된 리뷰를 올바른 파일로 이동
- game_id 통일 (게임명 기준 매핑)

### 5단계: 증분 데이터 수집 (필요시)

```bash
python incremental_collector.py
```
- 부족한 데이터 (팔로워, 동접자 등) 추가 수집

## ⚙️ 설정

### Chrome 디버그 모드 실행

Cloudflare 우회를 위해 Chrome 디버그 모드 필요:

```powershell
.\start_chrome_debug.ps1
```

또는 수동 실행:
```powershell
& "C:\Program Files\Google\Chrome\Application\chrome.exe" `
  --remote-debugging-port=9222 `
  --user-data-dir="C:\chrome_debug_profile"
```

### API 키 설정 (장르/리뷰 분석용)

`.env` 파일에 Claude API 키 설정:
```
CLAUDE_API_KEY=your_api_key_here
```

## 📊 데이터 출처

1. **월별 매출 게임**: https://store.steampowered.com/charts/topnewreleases/
2. **Next Fest**: https://store.steampowered.com/sale/nextfestmostplayed
3. **SteamDB 동접자**: https://steamdb.info/upcoming/?lastweek&sort=peak_desc
4. **SteamDB 팔로워**: https://steamdb.info/stats/trendingfollowers/
5. **게임 상세정보**: https://store.steampowered.com/app/{game_id}/
6. **리뷰**: https://steamcommunity.com/app/{game_id}/reviews/

## 📝 주의사항

1. **Chrome 디버그 모드**: SteamDB 크롤링 시 Cloudflare 우회를 위해 필수
2. **API Rate Limit**: Claude API 호출 간 1초 대기 (기본값)
3. **자동 저장**: Next Fest 수집 시 2개마다 자동 저장
4. **출력 경로**: 모든 결과물은 `data/` 폴더에 저장

## 🔧 트러블슈팅

### Chrome 연결 실패
```
1. 작업 관리자에서 모든 Chrome 프로세스 종료
2. start_chrome_debug.ps1 재실행
3. 스크립트 재실행
```

### Cloudflare 인증 실패
```
1. Chrome 디버그 모드 수동 실행
2. SteamDB 사이트 수동 접속하여 Cloudflare 인증
3. 스크립트 실행 (이미 열린 Chrome 사용)
```

## 📌 기획안 데이터 매핑

| 필요 데이터 | 스크립트 | 비고 |
|------------|---------|------|
| 월별 매출 등급 | `GT_new_cont_data_craw.py` | Gold/Silver/Bronze |
| Next Fest 순위 | `[0]GT_new_cont_data_craw_출처_5.py` | Most Played |
| 장르 분류 | `[1]GT_classification.py` | Claude API |
| 리뷰 분석 | `[2]~[4]GT_review.py` | Claude API |
| 팔로워 증가량 | `GT_new_cont_data_craw.py` | SteamDB |
| 최대 동접자 | `GT_new_cont_data_craw.py` | SteamDB |
| 위시리스트 순위 | ⚠️ **미구현** | 추후 개발 예정 |

---

**작성일**: 2025-12-03
**프로젝트**: 게임트렌드 신규 콘텐츠 분석
