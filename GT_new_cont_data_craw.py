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
    revenue_tier: str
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
    peak_players: str
    steamdb_rating: str
    follower_gain_7d: str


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


def scrape_chart_page(page: Page, year: int, month: int) -> List[Tuple[str, str]]:
    month_name = get_month_name(month)
    url = f"https://store.steampowered.com/charts/topnewreleases/{month_name}_{year}"
    
    print(f"\n{'='*80}\n차트 페이지 크롤링: {month_name} {year}\n{'='*80}\nURL: {url}")
    
    page.goto(url, wait_until="networkidle")
    time.sleep(2)
    
    games = []
    
    try:
        tier_data = page.evaluate("""() => {
            const results = { 'Gold': [], 'Silver': [], 'Bronze': [] };
            const allElements = Array.from(document.querySelectorAll('body *'));
            
            // Find tier header indices - check BOTH English and Korean names
            let goldHeaderIndex = -1, silverHeaderIndex = -1, bronzeHeaderIndex = -1;
            
            for (let i = 0; i < allElements.length; i++) {
                const el = allElements[i];
                const text = el.textContent?.trim();
                const parentClass = String(el.parentElement?.className || '');
                
                // Check if parent has the tier header class
                if (parentClass.includes('_2s_hQYvfnrZrKaBO-URg89')) {
                    if (text === 'Gold' || text === '골드') goldHeaderIndex = i;
                    else if (text === 'Silver' || text === '실버') silverHeaderIndex = i;
                    else if (text === 'Bronze' || text === '브론즈') bronzeHeaderIndex = i;
                }
            }
            
            // Collect games between tier headers
            const collectGames = (startIdx, endIdx, tier) => {
                const seen = new Set();
                for (let i = startIdx + 1; i < endIdx; i++) {
                    if (allElements[i].tagName === 'A' && 
                        allElements[i].href && 
                        allElements[i].href.includes('/app/')) {
                        const url = allElements[i].href;
                        if (!seen.has(url)) {
                            seen.add(url);
                            results[tier].push(url);
                        }
                    }
                }
            };
            
            if (goldHeaderIndex !== -1 && silverHeaderIndex !== -1) {
                collectGames(goldHeaderIndex, silverHeaderIndex, 'Gold');
            }
            if (silverHeaderIndex !== -1 && bronzeHeaderIndex !== -1) {
                collectGames(silverHeaderIndex, bronzeHeaderIndex, 'Silver');
            }
            if (bronzeHeaderIndex !== -1) {
                collectGames(bronzeHeaderIndex, allElements.length, 'Bronze');
                // Limit Bronze to 26 games max
                results['Bronze'] = results['Bronze'].slice(0, 26);
            }
            
            return results;
        }""")
        
        for tier in ['Gold', 'Silver', 'Bronze']:
            seen = set()
            for url in tier_data.get(tier, []):
                gid = extract_game_id(url)
                if gid and gid not in seen:
                    seen.add(gid)
                    games.append((tier, gid))
                    print(f"  [{tier}] {gid}")
        
        print(f"\n총 {len(games)}개 (Gold: {sum(1 for t,_ in games if t=='Gold')}, Silver: {sum(1 for t,_ in games if t=='Silver')}, Bronze: {sum(1 for t,_ in games if t=='Bronze')})")
    except Exception as e:
        print(f"오류: {e}")
    
    return games


def scrape_steamdb_data(page: Page, limit: Optional[int] = None) -> dict:
    url = "https://steamdb.info/upcoming/?lastweek&sort=peak_desc"
    print(f"\n{'='*80}\nSteamDB 크롤링\n{'='*80}\nURL: {url}")
    
    data = {}
    try:
        page.goto(url, wait_until="networkidle", timeout=30000)
        print("Cloudflare 인증 대기...")
        time.sleep(5)
        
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
    url = "https://steamdb.info/stats/trendingfollowers/"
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
    url = f"https://steamcommunity.com/app/{game_id}/{review_type}reviews/?browsefilter=toprated"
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
        
        for card in page.query_selector_all('.apphub_Card')[:limit]:
            te = card.query_selector('.apphub_CardTextContent, .content')
            if te:
                lines = [ln.strip() for ln in te.inner_text().strip().split('\n') if ln.strip() and not ln.strip().startswith('Posted:')]
                if lines:
                    txt = ' '.join(lines).replace(',', ';')
                    reviews.append(txt[:500] + '...' if len(txt) > 500 else txt)
        
        print(f"    {len(reviews)}개 수집")
    except Exception as e:
        print(f"    오류: {e}")
    
    return ', '.join(reviews)


def save_to_excel(games_data: List[GameData], year: int, month: int, output_dir: str = 'data'):
    fn = f"{output_dir}/steam_new_releases_{year}_{month:02d}.xlsx"
    print(f"\n{'='*80}\nExcel 저장: {fn}\n{'='*80}")
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year}_{month:02d}"
    
    headers = ['매출등급','게임 ID','게임명_영문','게임명_한국어','가격(정가)','가격(할인 중)',
               '평가','평가수','개발자','배급사','출시일','장르/태그','지원언어',
               '긍정평가_TOP10','부정평가_TOP10','최대 동접자','SteamDB 평점','최근 7일 팔로워 증가량']
    
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal='center')
    
    for i, g in enumerate(games_data, 2):
        ws.cell(i,1,g.revenue_tier)
        ws.cell(i,2,g.game_id)
        ws.cell(i,3,g.name_en)
        ws.cell(i,4,g.name_kr)
        ws.cell(i,5,g.price_original)
        ws.cell(i,6,g.price_discount)
        ws.cell(i,7,g.rating)
        ws.cell(i,8,g.rating_count)
        ws.cell(i,9,g.developer)
        ws.cell(i,10,g.publisher)
        ws.cell(i,11,g.release_date)
        ws.cell(i,12,g.genres)
        ws.cell(i,13,g.languages)
        ws.cell(i,14,g.positive_reviews)
        ws.cell(i,15,g.negative_reviews)
        ws.cell(i,16,g.peak_players)
        ws.cell(i,17,g.steamdb_rating)
        ws.cell(i,18,g.follower_gain_7d)
    
    for col in ws.columns:
        ml = max(len(str(c.value or '')) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(ml + 2, 50)
    
    wb.save(fn)
    print(f"{len(games_data)}개 저장 완료: {fn}")


def main(year: int, month: int, max_games: Optional[int] = None, steamdb_limit: Optional[int] = None):
    print(f"\n{'='*80}\nSteam 크롤링 시작\n{'='*80}\n{year}년 {month}월")
    if max_games:
        print(f"테스트: {max_games}개")
    print(f"{'='*80}")
    
    # Chrome 디버깅 모드 자동 실행
    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    # 별도 디버그 프로필 사용 (프로필 잠금 문제 해결)
    chrome_profile = r"C:\chrome_debug_profile"
    
    print(f"\n{'='*80}")
    print("Chrome 디버깅 모드 준비")
    print(f"{'='*80}")
    
    # 기존 Chrome 프로세스 강제 종료
    print("\n1. 기존 Chrome 프로세스 종료 중...")
    try:
        subprocess.run(["taskkill", "/F", "/IM", "chrome.exe"], 
                      capture_output=True, timeout=5)
        print("   ✅ Chrome 프로세스 종료됨")
        time.sleep(1)
    except:
        print("   ⚠️  Chrome 프로세스 없음 또는 종료 실패")
    
    # Chrome 실행
    print("\n2. Chrome 디버깅 모드 실행...")
    print(f"   프로필: {chrome_profile}")
    
    try:
        chrome_process = subprocess.Popen([
            chrome_path,
            "--remote-debugging-port=9222",
            f"--user-data-dir={chrome_profile}"
        ])
        print(f"   ✅ Chrome 실행됨 (PID: {chrome_process.pid})")
        print("   10초 대기 중...")
        time.sleep(10)  # 10초로 증가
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
        
        try:
            # 차트
            print("\n[단계 1/3] 차트 페이지 크롤링 시작...")
            tier_games = scrape_chart_page(page, year, month)
            if max_games:
                tier_games = tier_games[:max_games]
            print(f"[단계 1/3] 완료: {len(tier_games)}개 게임")
            
            # SteamDB - 최대 동접자 & 평점
            print("\n[단계 2/3] SteamDB 데이터 크롤링 시작...")
            try:
                steamdb_data = scrape_steamdb_data(page, limit=steamdb_limit)
                print(f"[단계 2/3] 완료: {len(steamdb_data)}개 수집")
            except Exception as e:
                print(f"[단계 2/3] 오류: {e}")
                steamdb_data = {}
            
            # SteamDB - 팔로워 증가량
            print("\n[단계 3/3] SteamDB 팔로워 데이터 크롤링 시작...")
            try:
                follower_data = scrape_steamdb_followers(page, limit=steamdb_limit)
                print(f"[단계 3/3] 완료: {len(follower_data)}개 수집")
            except Exception as e:
                print(f"[단계 3/3] 오류: {e}")
                follower_data = {}
            
            # 매출등급 게임
            tier_ids = set()
            for i, (tier, gid) in enumerate(tier_games, 1):
                tier_ids.add(gid)
                print(f"\n{'─'*80}\n[{i}/{len(tier_games)}] {gid} ({tier})\n{'─'*80}")
                
                try:
                    # 영문명
                    page.goto(f"https://store.steampowered.com/app/{gid}/", wait_until="networkidle", timeout=30000)
                    time.sleep(1)
                    ne = page.query_selector('#appHubAppName, .apphub_AppName')
                    name_en = ne.inner_text().strip() if ne else ''
                    
                    # 한국어 데이터
                    gd = scrape_game_details(page, gid)
                    gd['name_en'] = name_en or gd['name_kr']
                    time.sleep(1)
                    
                    # 리뷰
                    pr = scrape_reviews(page, gid, 'positive', 10)
                    time.sleep(1)
                    nr = scrape_reviews(page, gid, 'negative', 10)
                    time.sleep(1)
                    
                    # SteamDB 병합
                    if gid in steamdb_data:
                        pp = steamdb_data[gid]['peak_players']
                        sr = steamdb_data[gid]['rating']
                    else:
                        pp = sr = '-'
                    
                    # 팔로워 데이터 병합
                    fg = follower_data.get(gid, '-')
                    
                    games_data.append(GameData(
                        revenue_tier=convert_tier_to_korean(tier),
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
                        peak_players=pp,
                        steamdb_rating=sr,
                        follower_gain_7d=fg
                    ))
                    print(f"  완료: {gd.get('name_kr','')}")
                except Exception as e:
                    print(f"  오류: {e}")
            
            # 등급 외
            extra = [g for g in steamdb_data.keys() if g not in tier_ids]
            print(f"\n{'='*80}\n등급 외: {len(extra)}개\n{'='*80}")
            
            for i, gid in enumerate(extra, 1):
                print(f"\n[등급 외 {i}/{len(extra)}] {gid}")
                try:
                    page.goto(f"https://store.steampowered.com/app/{gid}/", wait_until="networkidle", timeout=30000)
                    time.sleep(1)
                    ne = page.query_selector('#appHubAppName, .apphub_AppName')
                    name_en = ne.inner_text().strip() if ne else ''
                    
                    gd = scrape_game_details(page, gid)
                    gd['name_en'] = name_en or gd['name_kr']
                    time.sleep(1)
                    
                    pr = scrape_reviews(page, gid, 'positive', 30)
                    time.sleep(1)
                    nr = scrape_reviews(page, gid, 'negative', 30)
                    time.sleep(1)
                    
                    games_data.append(GameData(
                        revenue_tier='등급 외',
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
                        peak_players=steamdb_data[gid]['peak_players'],
                        steamdb_rating=steamdb_data[gid]['rating'],
                        follower_gain_7d=follower_data.get(gid, '-')
                    ))
                    print(f"  완료: {gd.get('name_kr','')}")
                except Exception as e:
                    print(f"  오류: {e}")
            
            # 저장
            if games_data:
                save_to_excel(games_data, year, month)
        
        except Exception as e:
            print(f"\n오류: {e}")
            if games_data:
                save_to_excel(games_data, year, month)
        
        finally:
            browser.close()
            print(f"\n{'='*80}\n크롤링 완료\n{'='*80}")
            
            # Chrome 종료
            try:
                chrome_process.terminate()
                print("Chrome 프로세스 종료됨")
            except:
                pass


if __name__ == "__main__":
    cd = datetime.now()
    y = cd.year
    m = cd.month - 1
    if m <= 0:
        m, y = 12, y
    
    # 테스트
    main(y, m, steamdb_limit=100)
    
    # 전체
    # main(y, m, steamdb_limit=0)
