# -*- coding: utf-8 -*-
from playwright.sync_api import sync_playwright, Page
from datetime import datetime
from dataclasses import dataclass
from typing import List, Optional, Tuple
import time
import openpyxl
from openpyxl.styles import Font, Alignment
import re
import subprocess
import os


@dataclass
class GameData:
    index: int
    rank: int
    title: str
    url: str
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


def get_month_name(month: int) -> str:
    months = {1: "january", 2: "february", 3: "march", 4: "april", 5: "may", 6: "june", 
              7: "july", 8: "august", 9: "september", 10: "october", 11: "november", 12: "december"}
    return months.get(month if 1 <= month <= 12 else (12 if month <= 0 else 1), "january")


def extract_game_id(url: str) -> Optional[str]:
    match = re.search(r'/app/(\d+)', url)
    return match.group(1) if match else None


def convert_tier_to_korean(tier: str) -> str:
    return {"Gold": "골드", "Silver": "실버", "Bronze": "브론즈"}.get(tier, tier)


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


def scrape_nextfest_page(page: Page) -> List[Tuple[int, str, str]]:
    """Next Fest Most Played 페이지에서 게임 목록 수집
    
    Returns:
        List[Tuple[rank, title, url]]: (순위, 제목, URL) 튜플 리스트
    """
    url = "https://store.steampowered.com/sale/nextfestmostplayed"
    
    print(f"\n{'='*80}\nNext Fest Most Played 페이지 크롤링\n{'='*80}\nURL: {url}")
    
    page.goto(url, wait_until="networkidle")
    time.sleep(3)
    
    games = []
    
    try:
        # 페이지를 조금 스크롤해서 모든 게임 로드
        for _ in range(3):
            page.evaluate("window.scrollBy(0, 1000)")
            time.sleep(1)
        
        # .StoreSaleWidgetTitle 선택자로 게임 제목 및 URL 수집
        game_elements = page.query_selector_all('.StoreSaleWidgetTitle')
        
        print(f"\n{len(game_elements)}개 게임 발견")
        
        for rank, element in enumerate(game_elements, 1):
            try:
                title = element.inner_text().strip()
                # 부모 요소에서 URL 찾기
                parent_link = element.query_selector('xpath=ancestor::a[@href]')
                if parent_link:
                    game_url = parent_link.get_attribute('href')
                else:
                    # 직접 a 태그인 경우
                    game_url = element.query_selector('xpath=..').get_attribute('href') if element.query_selector('xpath=..') else None
                
                if not game_url:
                    # 다른 방식으로 URL 찾기 시도
                    game_container = element.query_selector('xpath=ancestor::*[contains(@class, "StoreSaleWidget")]')
                    if game_container:
                        link = game_container.query_selector('a[href*="/app/"]')
                        if link:
                            game_url = link.get_attribute('href')
                
                if game_url and title:
                    games.append((rank, title, game_url))
                    print(f"  [{rank}] {title}")
                    print(f"      {game_url}")
            except Exception as e:
                print(f"  오류 (항목 {rank}): {e}")
                continue
        
        print(f"\n총 {len(games)}개 수집 완료")
    except Exception as e:
        print(f"오류: {e}")
    
    return games


def scrape_steamdb_data(page: Page, limit: Optional[int] = None) -> dict:
    url = "https://steamdb.info/upcoming/?lastweek&sort=peak_desc" # 출처3
    print(f"\n{'='*80}\nSteamDB 크롤링\n{'='*80}\nURL: {url}")
    
    data = {}
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        print("Cloudflare 인증 대기...")
        time.sleep(2)
        
        if not page.query_selector('#DataTables_Table_0'):
            print("테이블 없음. 수동 인증 후 Enter...")
            input()
        
        if limit is not None:
            vm = {0:'-1',25:'25',50:'50',100:'100',250:'250',500:'500',1000:'1000',5000:'5000'}
            if limit in vm:
                page.select_option('#dt-length-0', vm[limit])
                time.sleep(1)
        
        rows = page.query_selector_all('#DataTables_Table_0 tbody tr.app')
        print(f"{len(rows)}개 발견")
        
        for row in rows:
            try:
                aid = row.get_attribute('data-appid')
                if aid:
                    cells = row.query_selector_all('td')
                    if len(cells) >= 10:
                        data[aid] = {
                            'peak_players': cells[9].get_attribute('data-sort') or cells[9].inner_text().strip(),
                            'rating': cells[5].get_attribute('data-sort') or cells[5].inner_text().strip()
                        }
            except:
                pass
        
        print(f"수집 완료: {len(data)}개")
    except Exception as e:
        print(f"오류: {e}")
    
    return data


def scrape_steamdb_followers(page: Page, limit: Optional[int] = None) -> dict:
    url = "https://steamdb.info/stats/trendingfollowers/" # 출처2
    print(f"\n{'='*80}\nSteamDB 팔로워 크롤링\n{'='*80}\nURL: {url}")
    
    data = {}
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        print("Cloudflare 인증 대기...")
        time.sleep(1)
        
        if not page.query_selector('#DataTables_Table_0'):
            print("테이블 없음. 수동 인증 후 Enter...")
            input()
        
        if limit is not None:
            vm = {0:'-1',25:'25',50:'50',100:'100',250:'250',500:'500',1000:'1000',5000:'5000'}
            if limit in vm:
                page.select_option('#dt-length-0', vm[limit])
                time.sleep(1)
        
        rows = page.query_selector_all('#DataTables_Table_0 tbody tr.app')
        print(f"{len(rows)}개 발견")
        
        for row in rows:
            try:
                aid = row.get_attribute('data-appid')
                if aid:
                    cells = row.query_selector_all('td')
                    if len(cells) >= 9:
                        # 8번째 td (0-indexed)가 7d Gain  
                        follower_gain = cells[8].get_attribute('data-sort') or cells[8].inner_text().strip()
                        # 숫자만 추출 ('+28,382' -> '28382')
                        follower_gain = follower_gain.replace('+', '').replace(',', '').strip()
                        data[aid] = follower_gain
            except:
                pass
        
        print(f"\n수집 완료: {len(data)}개")
    except Exception as e:
        print(f"오류: {e}")
    
    return data



def scrape_game_details(page: Page, game_id: str) -> dict:
    url = f"https://store.steampowered.com/app/{game_id}/?l=korean" 
    print(f"\n  상세정보(한국어): {url}")
    
    data = {k:'' for k in ['name_en','name_kr','price_original','price_discount','rating','developer','publisher','release_date','genres','languages']}
    data['rating_count'] = 0
    data['price_original'] = data['price_discount'] = '-'
    
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        time.sleep(1)
        
        # 연령확인
        if page.query_selector('#ageDay'):
            print("    연령확인...")
            page.select_option('#ageDay', '1')
            page.select_option('#ageMonth', 'January')
            page.select_option('#ageYear', '2000')
            btn = page.query_selector('#view_product_page_btn')
            if btn:
                btn.click()
                time.sleep(1)
        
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
    url = f"https://steamcommunity.com/app/{game_id}/{review_type}reviews/?browsefilter=toprated" # 리뷰
    print(f"  리뷰({review_type}): {url}")
    
    reviews = []
    
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        time.sleep(2)
        
        # contentcheck 버튼
        cb = page.query_selector('#responsive_page_template_content > div > div > div.contentcheck_btns_ctn > button:nth-child(1)')
        if cb:
            print("    contentcheck 클릭...")
            cb.click()
            time.sleep(1)
        
        # hub 버튼
        hb = page.query_selector('a.btn_darkblue_white_innerfade:has-text("View Community Hub")')
        if hb:
            print("    hub 클릭...")
            hb.click()
            time.sleep(2)
            rt = page.query_selector(f'a:has-text("{review_type.capitalize()} Reviews")')
            if rt:
                rt.click()
                time.sleep(1)

        # 50 정도 스크롤
        for _ in range(2):
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            time.sleep(0.5)
        
        # 기본 선택자로 리뷰 수집 시도
        review_cards = page.query_selector_all('.apphub_Card')
        
        # 선택자가 없는 경우 → 메인 페이지에서 필터 선택해서 수집
        if not review_cards:
            print(f" >> .apphub_Card 선택자 없음 → 메인 페이지에서 필터 선택 방식으로 수집")
            
            # 메인 게임 페이지로 이동
            main_url = f"https://store.steampowered.com/app/{game_id}/?l=korean"
            print(f"    → {main_url}")
            page.goto(main_url, wait_until="networkidle", timeout=30000)
            time.sleep(1)
            
            # 연령 확인
            if page.query_selector('#ageDay'):
                print("    연령확인...")
                page.select_option('#ageDay', '1')
                page.select_option('#ageMonth', 'January')
                page.select_option('#ageYear', '2000')
                btn = page.query_selector('#view_product_page_btn')
                if btn:
                    btn.click()
                    time.sleep(1)
            
            # 리뷰 섹션으로 스크롤 (여러 번 스크롤해서 리뷰 로드)
            for _ in range(3):
                page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                time.sleep(0.5)
            
            # # 필터 선택 전 10초 대기 (임시)
            # print("    필터 선택 전 10초 대기 중...")
            # time.sleep(10)
            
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
                            time.sleep(1)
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
                                    # 메뉴 닫기 (바깥쪽 클릭 또는 ESC)
                                    page.keyboard.press('Escape')
                                    time.sleep(1)
                                else:
                                    # 3. input 라디오 버튼 체크
                                    radio_input = page.query_selector(f'#{input_id}')
                                    if radio_input:
                                        # 라디오 버튼 클릭 (onchange 이벤트 자동 실행됨)
                                        radio_input.click(force=True)
                                        time.sleep(2)  # ShowFilteredReviews() 실행 대기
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
                        time.sleep(1)
                    except:
                        pass
            else:
                print(f"    ✅ 이미 원하는 필터가 선택되어 있음")
            
            # div.content[data-panel] 선택자로 리뷰 수집
            review_elements = page.query_selector_all('div.content[data-panel]')[:limit]
            
            for element in review_elements:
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


def save_to_excel(games_data: List[GameData], filename: str, output_dir: str = 'data'):
    """누적 저장: 기존 파일이 있으면 데이터 추가, 없으면 새로 생성"""
    fn = f"{output_dir}/{filename}"
    
    headers = ['Index', 'Rank', '제목', 'URL', '게임 ID', '게임명_영문', '게임명_한국어', 
               '가격(정가)', '가격(할인 중)', '평가', '평가수', '개발자', '배급사', '출시일', 
               '장르/태그', '지원언어', '긍정평가_TOP30', '부정평가_TOP30']
    
    # 기존 파일이 있는지 확인
    if os.path.exists(fn):
        print(f"\n{'='*80}\nExcel 누적 저장 (기존 파일에 추가): {fn}\n{'='*80}")
        wb = openpyxl.load_workbook(fn)
        ws = wb.active
        start_row = ws.max_row + 1  # 기존 데이터 다음 행부터
    else:
        print(f"\n{'='*80}\nExcel 새로 생성: {fn}\n{'='*80}")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Next Fest Most Played"
        
        # 헤더 작성
        for col, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=h)
            c.font = Font(bold=True)
            c.alignment = Alignment(horizontal='center')
        start_row = 2
    
    # 데이터 추가
    for i, g in enumerate(games_data):
        row = start_row + i
        ws.cell(row, 1, g.index)
        ws.cell(row, 2, g.rank)
        ws.cell(row, 3, g.title)
        ws.cell(row, 4, g.url)
        ws.cell(row, 5, g.game_id)
        ws.cell(row, 6, g.name_en)
        ws.cell(row, 7, g.name_kr)
        ws.cell(row, 8, g.price_original)
        ws.cell(row, 9, g.price_discount)
        ws.cell(row, 10, g.rating)
        ws.cell(row, 11, g.rating_count)
        ws.cell(row, 12, g.developer)
        ws.cell(row, 13, g.publisher)
        ws.cell(row, 14, g.release_date)
        ws.cell(row, 15, g.genres)
        ws.cell(row, 16, g.languages)
        ws.cell(row, 17, g.positive_reviews)
        ws.cell(row, 18, g.negative_reviews)
    
    # 열 너비 조정
    for col in ws.columns:
        ml = max(len(str(c.value or '')) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(ml + 2, 50)
    
    wb.save(fn)
    total_count = ws.max_row - 1  # 헤더 제외
    print(f"저장 완료: {len(games_data)}개 추가 (총 {total_count}개) → {fn}")


def main(max_games: Optional[int] = None):
    print(f"\n{'='*80}\nSteam Next Fest Most Played 크롤링 시작\n{'='*80}")
    if max_games:
        print(f"테스트: {max_games}개만 수집")
    print(f"{'='*80}")
    
    # 파일명 생성 (세션 시작 시 한 번만)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"steam_nextfest_mostplayed_{timestamp}.xlsx"
    print(f"출력 파일: {output_filename}")
    print(f"💾 2개 수집마다 자동 저장됩니다.\n")
    
    # Chrome 디버깅 모드 자동 실행
    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    # 별도 디버그 프로필 사용 (프로필 잠금 문제 해결)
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
    temp_batch = []  # 2개씩 모으는 임시 배치
    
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
                    print("1. 수동으로 Chrome을 --remote-debugging-port=9222 옵션으로 실행")
                    print(f"2. 또는: chrome.exe --remote-debugging-port=9222 --user-data-dir={chrome_profile}")
                    if chrome_process:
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
            if chrome_process:
                chrome_process.terminate()
            return
        
        try:
            # Next Fest Most Played 페이지에서 게임 목록 수집
            nextfest_games = scrape_nextfest_page(page)
            
            # 테스트 모드인 경우 제한
            if max_games:
                nextfest_games = nextfest_games[:max_games]
            
            print(f"\n{'='*80}\n총 {len(nextfest_games)}개 게임 상세정보 수집 시작\n{'='*80}")
            
            # 각 게임 상세정보 수집
            for idx, (rank, title, game_url) in enumerate(nextfest_games, 1):
                game_id = extract_game_id(game_url)
                
                if not game_id:
                    print(f"\n[{idx}/{len(nextfest_games)}] {title} - 게임 ID 추출 실패")
                    continue
                
                print(f"\n{'─'*80}\n[{idx}/{len(nextfest_games)}] Rank {rank}: {title}\n{'─'*80}")
                print(f"  Game ID: {game_id}")
                
                try:
                    # 영문명 수집 (출처 4)
                    page.goto(f"https://store.steampowered.com/app/{game_id}/", wait_until="networkidle", timeout=30000)
                    time.sleep(1)
                    ne = page.query_selector('#appHubAppName, .apphub_AppName')
                    name_en = ne.inner_text().strip() if ne else title
                    
                    # 한국어 상세정보 수집 (출처 4)
                    print("  → 상세정보 수집 중...")
                    gd = scrape_game_details(page, game_id)
                    gd['name_en'] = name_en
                    time.sleep(1)
                    
                    # 긍정 리뷰 수집
                    print("  → 긍정 리뷰 수집 중...")
                    pr = scrape_reviews(page, game_id, 'positive', 30)
                    time.sleep(1)
                    
                    # 부정 리뷰 수집
                    print("  → 부정 리뷰 수집 중...")
                    nr = scrape_reviews(page, game_id, 'negative', 30)
                    time.sleep(1)
                    
                    game_data = GameData(
                        index=idx,
                        rank=rank,
                        title=title,
                        url=game_url,
                        game_id=game_id,
                        name_en=gd.get('name_en', name_en),
                        name_kr=gd.get('name_kr', ''),
                        price_original=gd.get('price_original', '-'),
                        price_discount=gd.get('price_discount', '-'),
                        rating=gd.get('rating', ''),
                        rating_count=gd.get('rating_count', 0),
                        developer=gd.get('developer', ''),
                        publisher=gd.get('publisher', ''),
                        release_date=gd.get('release_date', ''),
                        genres=gd.get('genres', ''),
                        languages=gd.get('languages', ''),
                        positive_reviews=pr,
                        negative_reviews=nr
                    )
                    
                    games_data.append(game_data)
                    temp_batch.append(game_data)
                    print(f"  ✅ 완료: {gd.get('name_kr', title)}")
                    
                    # 2개씩 모이면 중간 저장
                    if len(temp_batch) >= 2:
                        print(f"\n💾 중간 저장 ({len(games_data)}개 누적)")
                        save_to_excel(temp_batch, output_filename)
                        temp_batch = []  # 배치 초기화
                    
                except Exception as e:
                    print(f"  ❌ 오류: {e}")
            
            # 남은 데이터 저장 (홀수 개인 경우)
            if temp_batch:
                print(f"\n💾 최종 저장 (남은 {len(temp_batch)}개)")
                save_to_excel(temp_batch, output_filename)
        
        except Exception as e:
            print(f"\n오류: {e}")
            # 오류 발생 시에도 수집된 데이터 저장
            if temp_batch:
                print(f"\n💾 오류 발생 - 수집된 데이터 저장 중...")
                save_to_excel(temp_batch, output_filename)
        
        finally:
            browser.close()
            print(f"\n{'='*80}\n크롤링 완료\n{'='*80}")
            print(f"총 {len(games_data)}개 게임 수집 완료")
            print(f"저장 위치: {output_filename}")
            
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
    # 테스트: 5개만 수집
    # main(max_games=5)
    
    # 전체 수집
    main()
