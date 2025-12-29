# -*- coding: utf-8 -*-
from playwright.sync_api import sync_playwright, Page
from datetime import datetime
from dataclasses import dataclass
from typing import List, Optional
import time
import openpyxl
from openpyxl.styles import Font, Alignment
import re
import subprocess
import os


@dataclass
class GameData:
    index: int
    rank: str
    game_id: str
    name_en: str
    name_kr: str
    price_original: str
    price_discount: str
    rating: str
    rating_count: int
    developer: str
    publisher: str
    release_date: str
    genres: str
    languages: str
    positive_reviews: str
    negative_reviews: str
    steamdb_rating: str
    followers: str
    online_players: str
    peak_players: str


def extract_game_id(url: str) -> Optional[str]:
    match = re.search(r'/app/(\d+)', url)
    return match.group(1) if match else None


def parse_korean_date(date_str: str) -> str:
    try:
        match = re.search(r'(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일', date_str)
        if match:
            year, month, day = match.groups()
            return f"{year}-{int(month):02d}-{int(day):02d}"
    except:
        pass
    return date_str


def extract_number_from_parentheses(text: str) -> int:
    try:
        match = re.search(r'\(([\d,]+)\)', text)
        if match:
            return int(match.group(1).replace(',', ''))
    except:
        pass
    return 0


def scrape_steamdb_globaltopsellers(page: Page, year: int, month: int, limit: Optional[int] = None) -> List[dict]:
    """SteamDB의 Top Currently Global Selling Steam Games 페이지에서 데이터 수집"""
    # 날짜 범위 설정 (해당 월의 1일 ~ 말일)
    from calendar import monthrange
    last_day = monthrange(year, month)[1]
    min_release = f"{year}-{month:02d}-01"
    max_release = f"{year}-{month:02d}-{last_day}"

    url = f"https://steamdb.info/stats/globaltopsellers/?max_release={max_release}&min_release={min_release}"
    print(f"\n{'='*80}\nSteamDB Top Global Selling Games 크롤링\n{'='*80}\nURL: {url}")
    print(f"기간: {min_release} ~ {max_release}")

    games = []

    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        print("Cloudflare 인증 대기...")
        time.sleep(5)

        # 테이블 확인
        if not page.query_selector('#DataTables_Table_0'):
            print("테이블을 찾을 수 없습니다. 수동 인증 후 Enter를 눌러주세요...")
            input()

        # 표시 개수 설정
        if limit is not None:
            value_map = {0:'-1', 25:'25', 50:'50', 100:'100', 250:'250', 500:'500', 1000:'1000', 5000:'5000'}
            if limit in value_map:
                try:
                    page.select_option('#dt-length-0', value_map[limit])
                    time.sleep(2)
                    print(f"표시 개수를 {limit}개로 설정")
                except:
                    print("표시 개수 설정 실패, 기본값 사용")

        # 테이블 행 수집
        rows = page.query_selector_all('#DataTables_Table_0 tbody tr.app')
        print(f"{len(rows)}개 게임 발견")

        for idx, row in enumerate(rows, 1):
            try:
                app_id = row.get_attribute('data-appid')
                if not app_id:
                    continue

                cells = row.query_selector_all('td')
                if len(cells) < 10:
                    continue

                # 순위 (0번째 열, data-sort 속성 사용)
                rank = cells[0].get_attribute('data-sort') or cells[0].inner_text().strip()

                # SteamDB 평점 (5번째 열, data-sort 속성 사용)
                steamdb_rating = cells[5].get_attribute('data-sort') or cells[5].inner_text().strip()

                # 팔로워 수 (7번째 열, data-sort 속성 사용)
                followers = cells[7].get_attribute('data-sort') or cells[7].inner_text().strip()

                # 온라인 플레이어 수 (8번째 열, data-sort 속성 사용)
                online_players = cells[8].get_attribute('data-sort') or cells[8].inner_text().strip()

                # 최대 동접자 (9번째 열, data-sort 속성 사용)
                peak_players = cells[9].get_attribute('data-sort') or cells[9].inner_text().strip()

                game_info = {
                    'rank': rank,
                    'app_id': app_id,
                    'steamdb_rating': steamdb_rating,
                    'followers': followers,
                    'online_players': online_players,
                    'peak_players': peak_players
                }

                games.append(game_info)
                print(f"  [{idx}] {app_id} - 순위: {rank}, 평점: {steamdb_rating}, 팔로워: {followers}, 온라인: {online_players}, 최대동접: {peak_players}")

            except Exception as e:
                print(f"  행 {idx} 파싱 오류: {e}")
                continue

        print(f"\n수집 완료: {len(games)}개")

    except Exception as e:
        print(f"오류 발생: {e}")

    return games


def scrape_game_details(page: Page, game_id: str) -> dict:
    """Steam 스토어에서 게임 상세 정보 수집"""
    url = f"https://store.steampowered.com/app/{game_id}/?l=korean"
    print(f"\n  상세정보(한국어): {url}")

    data = {k:'' for k in ['name_en','name_kr','price_original','price_discount','rating','developer','publisher','release_date','genres','languages']}
    data['rating_count'] = 0
    data['price_original'] = data['price_discount'] = '-'

    try:
        page.goto(url, wait_until="networkidle", timeout=30000)

        # 연령확인
        if page.query_selector('#ageDay'):
            print("    연령확인...")
            page.select_option('#ageDay', '1')
            page.select_option('#ageMonth', 'January')
            page.select_option('#ageYear', '2000')
            btn = page.query_selector('#view_product_page_btn')
            if btn:
                btn.click()
                page.wait_for_load_state("networkidle")

        # 게임명
        ne = page.query_selector('#appHubAppName, .apphub_AppName')
        if ne:
            data['name_kr'] = ne.inner_text().strip()
            data['name_en'] = data['name_kr']

        # 가격
        op = page.query_selector('.discount_original_price')
        dp = page.query_selector('.discount_final_price')
        if op and dp:
            data['price_original'] = op.inner_text().strip()
            data['price_discount'] = dp.inner_text().strip()
        else:
            rp = page.query_selector('.game_purchase_price')
            if rp:
                pt = rp.inner_text().strip()
                data['price_original'] = '무료' if any(x in pt.lower() for x in ['free','무료']) else pt
                data['price_discount'] = '-'

        # 평가
        for row in page.query_selector_all('.user_reviews_summary_row'):
            re = row.query_selector('.game_review_summary')
            if re:
                data['rating'] = re.inner_text().strip()
                data['rating_count'] = extract_number_from_parentheses(row.inner_text())
                break

        # 개발자/배급사
        slinks = page.query_selector_all('div.summary.column > a')
        if len(slinks) >= 1:
            data['developer'] = slinks[0].inner_text().strip()
        if len(slinks) >= 2:
            data['publisher'] = slinks[1].inner_text().strip()

        # 출시일
        de = page.query_selector('.release_date .date')
        if de:
            data['release_date'] = parse_korean_date(de.inner_text().strip())

        # 장르
        data['genres'] = ', '.join([g.inner_text().strip() for g in page.query_selector_all('.app_tag, a.app_tag')[:10] if g.inner_text().strip()])

        # 언어
        lt = page.query_selector('table.game_language_options')
        if lt:
            langs = []
            for row in lt.query_selector_all('tr')[1:]:
                cells = row.query_selector_all('td')
                if len(cells) >= 2 and '✔' in cells[1].inner_text():
                    langs.append(cells[0].inner_text().strip())
            data['languages'] = ', '.join(langs)

    except Exception as e:
        print(f"    오류: {e}")

    return data


def scrape_reviews(page: Page, game_id: str, review_type: str = 'positive', limit: int = 30) -> str:
    """Steam 커뮤니티에서 리뷰 수집 (폴백 포함) - 영어로 수집"""
    url = f"https://steamcommunity.com/app/{game_id}/{review_type}reviews/?browsefilter=toprated&l=english"
    print(f"  리뷰({review_type}, 영어): {url}")

    reviews = []

    try:
        page.goto(url, wait_until="networkidle", timeout=30000)

        # contentcheck 버튼
        cb = page.query_selector('#responsive_page_template_content > div > div > div.contentcheck_btns_ctn > button:nth-child(1)')
        if cb:
            print("    contentcheck 클릭...")
            cb.click()
            time.sleep(0.3)

        # hub 버튼
        hb = page.query_selector('a.btn_darkblue_white_innerfade:has-text("View Community Hub")')
        if hb:
            print("    hub 클릭...")
            hb.click()
            page.wait_for_load_state("networkidle")
            rt = page.query_selector(f'a:has-text("{review_type.capitalize()} Reviews")')
            if rt:
                rt.click()
                time.sleep(0.3)

        # 스크롤 (30개 로드를 위해 더 많이 스크롤)
        for _ in range(5):
            page.evaluate("window.scrollBy(0, 1500)")
            time.sleep(0.2)

        # 기본 선택자로 리뷰 수집 시도
        review_cards = page.query_selector_all('.apphub_Card')
        print(f"    .apphub_Card 선택자로 {len(review_cards)}개 발견")

        # 선택자가 없는 경우 → 메인 페이지에서 필터 선택해서 수집
        if not review_cards:
            print(f" >> .apphub_Card 선택자 없음 → 메인 페이지에서 필터 선택 방식으로 수집")

            # 메인 게임 페이지로 이동 (영어)
            main_url = f"https://store.steampowered.com/app/{game_id}/?l=english"
            print(f"    → {main_url}")
            page.goto(main_url, wait_until="networkidle", timeout=30000)

            # 연령 확인
            if page.query_selector('#ageDay'):
                print("    연령확인...")
                page.select_option('#ageDay', '1')
                page.select_option('#ageMonth', 'January')
                page.select_option('#ageYear', '2000')
                btn = page.query_selector('#view_product_page_btn')
                if btn:
                    btn.click()
                    page.wait_for_load_state("networkidle")

            # 리뷰 섹션으로 스크롤 (30개 로드를 위해 더 많이 스크롤)
            for _ in range(5):
                page.evaluate("window.scrollBy(0, 1500)")
                time.sleep(0.2)

            # 현재 활성화된 필터 확인
            current_filter = page.query_selector('#reviews_filter_type')
            current_filter_text = current_filter.inner_text().strip().lower() if current_filter and current_filter.is_visible() else ""

            print(f"    현재 필터: {current_filter_text}")
            print(f"    → {'긍정' if review_type == 'positive' else '부정'} 필터로 변경 시도")

            # 이미 원하는 필터가 선택되어 있는지 확인
            target_filter = review_type  # 'positive' or 'negative'
            needs_change = target_filter not in current_filter_text

            if needs_change:
                try:
                    # 1. 평가 유형 필터 버튼 찾기 및 클릭
                    filter_button = page.query_selector('.user_reviews_filter_menu button.title[aria-controls="review_type_flyout"]')
                    if not filter_button:
                        filter_button = page.query_selector('.user_reviews_filter_menu button.title')

                    if filter_button:
                        # 버튼이 보이는지 확인
                        if not filter_button.is_visible():
                            print(f"    ⚠️ 필터 버튼이 보이지 않음")
                        else:
                            filter_button.click()
                            time.sleep(0.3)
                            print(f"    ✅ 필터 메뉴 열림")

                            # 2. 리뷰 타입 라디오 버튼 선택
                            input_id = f"review_type_{review_type}"  # 'review_type_positive' or 'review_type_negative'

                            # 먼저 label에서 리뷰 개수 확인
                            label_selector = f'label[for="{input_id}"]'
                            filter_label = page.query_selector(label_selector)

                            if filter_label:
                                # 리뷰 개수 확인
                                label_text = filter_label.inner_text()
                                review_count_match = re.search(r'\((\d+(?:,\d+)*)\)', label_text)
                                review_count = int(review_count_match.group(1).replace(',', '')) if review_count_match else 0

                                if review_count == 0:
                                    print(f"    ⚠️ {review_type} 리뷰가 0개 - 스킵")
                                    page.keyboard.press('Escape')
                                else:
                                    # 3. input 라디오 버튼 체크
                                    radio_input = page.query_selector(f'#{input_id}')
                                    if radio_input:
                                        # 라디오 버튼 클릭 (onchange 이벤트 자동 실행됨)
                                        radio_input.click(force=True)
                                        time.sleep(1)  # ShowFilteredReviews() 실행 대기
                                        print(f"    ✅ 필터 변경 완료 ({review_count}개 리뷰)")
                                    else:
                                        print(f"    ⚠️ 라디오 버튼 없음: #{input_id}")
                            else:
                                print(f"    ⚠️ {review_type} 필터 label 없음")
                    else:
                        print(f"    ⚠️ 필터 버튼을 찾을 수 없음")

                except Exception as e:
                    print(f"    ⚠️ 필터 변경 실패: {e}")
                    print(f"    → 기본 필터 그대로 사용")
                    try:
                        page.keyboard.press('Escape')
                    except:
                        pass
            else:
                print(f"    ✅ 이미 원하는 필터가 선택되어 있음")

            # div.content[data-panel] 선택자로 리뷰 수집
            review_elements = page.query_selector_all('div.content[data-panel]')
            print(f"    div.content[data-panel] 선택자로 {len(review_elements)}개 발견")

            for element in review_elements[:limit]:
                try:
                    text = element.inner_text().strip()
                    lines = [ln.strip() for ln in text.split('\n') if ln.strip() and not ln.strip().startswith('Posted:')]
                    if lines:
                        txt = ' '.join(lines).replace(',', ';')
                        reviews.append(txt[:500] + '...' if len(txt) > 500 else txt)
                except:
                    continue

            print(f"    {len(reviews)}개 수집 (메인 페이지)")

        else:
            # 기존 방식으로 수집
            for card in review_cards[:limit]:
                te = card.query_selector('.apphub_CardTextContent, .content')
                if te:
                    lines = [ln.strip() for ln in te.inner_text().strip().split('\n') if ln.strip() and not ln.strip().startswith('Posted:')]
                    if lines:
                        txt = ' '.join(lines).replace(',', ';')
                        reviews.append(txt[:500] + '...' if len(txt) > 500 else txt)

            print(f"    {len(reviews)}개 수집")

    except Exception as e:
        print(f"    오류: {e}")

    return '<REVIEW>'.join(reviews) if reviews else ''


def save_to_excel(games_data: List[GameData], year: int, month: int, output_dir: str = 'data'):
    """수집한 데이터를 엑셀 파일로 저장"""
    fn = f"{output_dir}/steam_new_releases_{year}_{month:02d}_ver2.xlsx"
    print(f"\n{'='*80}\nExcel 저장: {fn}\n{'='*80}")

    # 출력 디렉토리 생성
    os.makedirs(output_dir, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year}_{month:02d}"

    headers = ['Index','순위','게임 ID','게임명_영문','게임명_한국어','가격(정가)','가격(할인 중)',
               '평가','평가수','개발자','배급사','출시일','장르/태그','지원언어',
               '긍정평가_TOP30','부정평가_TOP30','SteamDB 평점','팔로워 수','온라인 플레이어 수','최대 동접자']

    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal='center')

    for i, g in enumerate(games_data, 2):
        ws.cell(i,1,g.index)
        ws.cell(i,2,g.rank)
        ws.cell(i,3,g.game_id)
        ws.cell(i,4,g.name_en)
        ws.cell(i,5,g.name_kr)
        ws.cell(i,6,g.price_original)
        ws.cell(i,7,g.price_discount)
        ws.cell(i,8,g.rating)
        ws.cell(i,9,g.rating_count)
        ws.cell(i,10,g.developer)
        ws.cell(i,11,g.publisher)
        ws.cell(i,12,g.release_date)
        ws.cell(i,13,g.genres)
        ws.cell(i,14,g.languages)
        ws.cell(i,15,g.positive_reviews)
        ws.cell(i,16,g.negative_reviews)
        ws.cell(i,17,g.steamdb_rating)
        ws.cell(i,18,g.followers)
        ws.cell(i,19,g.online_players)
        ws.cell(i,20,g.peak_players)

    for col in ws.columns:
        ml = max(len(str(c.value or '')) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(ml + 2, 50)

    wb.save(fn)
    print(f"{len(games_data)}개 저장 완료: {fn}")


def main(year: Optional[int] = None, month: Optional[int] = None, max_games: Optional[int] = None, steamdb_limit: Optional[int] = 100):
    # 기본값: 전월 데이터
    if year is None or month is None:
        cd = datetime.now()
        year = cd.year
        month = cd.month - 1
        if month <= 0:
            month, year = 12, year - 1

    print(f"\n{'='*80}\nSteam 크롤링 시작 (ver2)\n{'='*80}\n{year}년 {month}월")
    if max_games:
        print(f"제한: {max_games}개만 수집")
    print(f"{'='*80}")

    # Chrome 디버깅 모드 자동 실행
    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    chrome_profile = r"C:\chrome_debug_profile"

    print(f"\n{'='*80}")
    print("Chrome 디버깅 모드 준비")
    print(f"{'='*80}")

    chrome_process = None

    # 먼저 기존 디버깅 포트 연결 시도
    print("\n1. 기존 디버깅 포트(9222) 확인 중...")
    existing_connection = False

    # Chrome 실행 여부 확인
    try:
        import socket
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        result = sock.connect_ex(('localhost', 9222))
        sock.close()

        if result == 0:
            print("   ✅ 이미 디버깅 포트가 실행 중입니다")
            existing_connection = True
        else:
            print("   ⚠️  디버깅 포트 없음 - 새로 실행합니다")
    except:
        print("   ⚠️  포트 확인 실패 - 새로 실행합니다")

    # 디버깅 포트가 없으면 Chrome 실행
    if not existing_connection:
        print("\n2. Chrome 디버깅 모드 실행...")
        print(f"   프로필: {chrome_profile}")
        print("   ⚠️  주의: 기존 Chrome 브라우저는 종료하지 않습니다!")

        try:
            chrome_process = subprocess.Popen([
                chrome_path,
                "--remote-debugging-port=9222",
                f"--user-data-dir={chrome_profile}"
            ])
            print(f"   ✅ Chrome 실행됨 (PID: {chrome_process.pid})")
            print("   5초 대기 중...")
            time.sleep(5)
        except Exception as e:
            print(f"   ❌ Chrome 실행 실패: {e}")
            return

    games_data = []

    with sync_playwright() as p:
        # Chrome 연결 (재시도 3회)
        browser = None
        print("\n3. Chrome 연결 시도...")

        for attempt in range(3):
            try:
                print(f"   시도 {attempt + 1}/3...")
                browser = p.chromium.connect_over_cdp("http://localhost:9222")
                print("   ✅ Chrome 연결 성공!\n")
                break
            except Exception as e:
                if attempt < 2:
                    print(f"   ⚠️  연결 실패, 5초 후 재시도...")
                    time.sleep(5)
                else:
                    print(f"\n   ❌ Chrome 연결 최종 실패: {e}")
                    print("\n해결 방법:")
                    print("1. 작업 관리자에서 Chrome 프로세스를 모두 종료")
                    print("2. 스크립트를 다시 실행")
                    chrome_process.terminate()
                    return

        # 페이지 설정
        try:
            contexts = browser.contexts
            if contexts:
                context = contexts[0]
                pages = context.pages
                page = pages[0] if pages else context.new_page()
            else:
                context = browser.new_context()
                page = context.new_page()
        except Exception as e:
            print(f"❌ 페이지 설정 실패: {e}")
            chrome_process.terminate()
            return

        try:
            # 단계 1: SteamDB Top Global Selling Games 크롤링
            print("\n[단계 1/3] SteamDB Top Global Selling Games 크롤링 시작...")
            steamdb_games = scrape_steamdb_globaltopsellers(page, year, month, limit=steamdb_limit)

            if max_games:
                steamdb_games = steamdb_games[:max_games]

            print(f"[단계 1/3] 완료: {len(steamdb_games)}개 게임")

            # 단계 2 & 3: 각 게임의 Steam 상세정보와 리뷰 수집
            print(f"\n[단계 2/3] Steam 상세정보 및 리뷰 크롤링 시작...")

            for i, game_info in enumerate(steamdb_games, 1):
                gid = game_info['app_id']
                print(f"\n{'─'*80}\n[{i}/{len(steamdb_games)}] {gid} (순위: {game_info['rank']})\n{'─'*80}")

                try:
                    # 1. 한국어 페이지에서 한국어 게임명 및 상세정보 수집
                    gd = scrape_game_details(page, gid)

                    # 2. 영어 페이지에서 영어 게임명 수집
                    page.goto(f"https://store.steampowered.com/app/{gid}/?l=english", wait_until="networkidle", timeout=30000)
                    ne = page.query_selector('#appHubAppName, .apphub_AppName')
                    name_en = ne.inner_text().strip() if ne else ''
                    gd['name_en'] = name_en or gd['name_kr']

                    # 3. 리뷰 수집 (영어)
                    pr = scrape_reviews(page, gid, 'positive', 30)
                    nr = scrape_reviews(page, gid, 'negative', 30)

                    # GameData 객체 생성
                    games_data.append(GameData(
                        index=i,  # 순차 번호 (1, 2, 3, ...)
                        rank=str(i),  # 순위도 순차 번호로 (1, 2, 3, ...)
                        game_id=gid,
                        name_en=gd.get('name_en',''),
                        name_kr=gd.get('name_kr',''),
                        price_original=gd.get('price_original','-'),
                        price_discount=gd.get('price_discount','-'),
                        rating=gd.get('rating',''),
                        rating_count=gd.get('rating_count',0),
                        developer=gd.get('developer',''),
                        publisher=gd.get('publisher',''),
                        release_date=gd.get('release_date',''),
                        genres=gd.get('genres',''),
                        languages=gd.get('languages',''),
                        positive_reviews=pr,
                        negative_reviews=nr,
                        steamdb_rating=game_info['steamdb_rating'],
                        followers=game_info['followers'],
                        online_players=game_info['online_players'],
                        peak_players=game_info['peak_players']
                    ))
                    print(f"  ✅ 완료: {gd.get('name_kr','')}")
                except Exception as e:
                    print(f"  ❌ 오류: {e}")

            print(f"\n[단계 2/3] 완료: {len(games_data)}개 게임 정보 수집")

            # 저장
            if games_data:
                save_to_excel(games_data, year, month)

        except Exception as e:
            print(f"\n오류 발생: {e}")
            if games_data:
                save_to_excel(games_data, year, month)

        finally:
            browser.close()
            print(f"\n{'='*80}\n크롤링 완료\n{'='*80}")

            # Chrome 종료 (스크립트가 실행한 경우에만)
            if chrome_process:
                try:
                    chrome_process.terminate()
                    print("\n스크립트가 실행한 Chrome 프로세스 종료됨")
                except:
                    pass
            else:
                print("\n⚠️  Chrome은 계속 실행 중입니다 (수동으로 종료하세요)")


if __name__ == "__main__":
    import sys

    # 명령줄 인자 처리
    # 사용법: python GT_new_cont_data_craw(ver2).py [year] [month]
    # 예시: python GT_new_cont_data_craw(ver2).py 2025 10

    year = None
    month = None

    if len(sys.argv) >= 3:
        try:
            year = int(sys.argv[1])
            month = int(sys.argv[2])
            print(f"명령줄 인자로 지정된 날짜: {year}년 {month}월")
        except ValueError:
            print("오류: 올바른 숫자 형식의 년도와 월을 입력해주세요.")
            print("사용법: python GT_new_cont_data_craw(ver2).py [year] [month]")
            print("예시: python GT_new_cont_data_craw(ver2).py 2025 10")
            sys.exit(1)

    # 실행
    main(year=year, month=month)
