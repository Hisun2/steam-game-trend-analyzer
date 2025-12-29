# -*- coding: utf-8 -*-
"""
부족한 데이터 추가 수집 스크립트
"""
from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, Alignment
import os
import subprocess
import time
from GT_new_cont_data_craw import scrape_steamdb_data, scrape_steamdb_followers


def check_missing_data(file_path: str) -> dict:
    """
    Excel 파일을 읽어서 어떤 데이터가 부족한지 확인
    
    Returns:
        dict: {
            'needs_peak': bool,
            'needs_rating': bool, 
            'needs_follower': bool,
            'all_game_ids': list
        }
    """
    print(f"\n{'='*80}")
    print(f"기존 파일 분석: {file_path}")
    print(f"{'='*80}\n")
    
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    
    # 헤더 찾기
    headers = {}
    for col_idx, cell in enumerate(ws[1], 1):
        if cell.value:
            headers[cell.value] = col_idx
    
    # 필요한 컬럼 확인
    required_cols = {
        '게임 ID': 'game_id_col',
        '최대 동접자': 'peak_col',
        'SteamDB 평점': 'rating_col',
        '최근 7일 팔로워 증가량': 'follower_col'
    }
    
    col_indices = {}
    for col_name, var_name in required_cols.items():
        if col_name in headers:
            col_indices[var_name] = headers[col_name]
        else:
            print(f"⚠️  컬럼 '{col_name}' 없음")
            return None
    
    # 데이터 분석
    all_game_ids = []
    peak_count = 0
    rating_count = 0
    follower_count = 0
    
    for row_idx in range(2, ws.max_row + 1):
        game_id = ws.cell(row_idx, col_indices['game_id_col']).value
        if game_id:
            all_game_ids.append(str(game_id))
        
        peak_val = ws.cell(row_idx, col_indices['peak_col']).value
        if peak_val and str(peak_val).strip() not in ['-', '']:
            peak_count += 1
        
        rating_val = ws.cell(row_idx, col_indices['rating_col']).value
        if rating_val and str(rating_val).strip() not in ['-', '']:
            rating_count += 1
        
        follower_val = ws.cell(row_idx, col_indices['follower_col']).value
        if follower_val and str(follower_val).strip() not in ['-', '']:
            follower_count += 1
    
    wb.close()
    
    print(f"총 게임 수: {len(all_game_ids)}개")
    print(f"\n[SteamDB 데이터 현황]")
    print(f"  최대 동접자: {peak_count}개 (목표: 100개)")
    print(f"  SteamDB 평점: {rating_count}개 (목표: 100개)")
    print(f"  최근 7일 팔로워 증가량: {follower_count}개 (목표: 100개)")
    
    needs_peak = peak_count < 100
    needs_rating = rating_count < 100
    needs_follower = follower_count < 100
    
    print(f"\n[재수집 필요 여부]")
    print(f"  최대 동접자 & SteamDB 평점: {'✅ 필요' if (needs_peak or needs_rating) else '✓ 충분'}")
    print(f"  최근 7일 팔로워 증가량: {'✅ 필요' if needs_follower else '✓ 충분'}")
    
    return {
        'needs_steamdb': needs_peak or needs_rating,
        'needs_follower': needs_follower,
        'all_game_ids': all_game_ids
    }


def merge_and_save(original_file: str, page, steamdb_data: dict, follower_data: dict, year: int, month: int):
    """
    기존 Excel 데이터와 새로 수집한 데이터를 병합하여 저장
    1. 기존 게임의 팔로워 데이터 업데이트
    2. 새 게임 ID들의 전체 정보 수집 후 하단에 추가
    """
    from GT_new_cont_data_craw import scrape_game_details, scrape_reviews, GameData, convert_tier_to_korean
    
    print(f"\n{'='*80}")
    print("데이터 병합 중...")
    print(f"{'='*80}\n")
    
    wb = openpyxl.load_workbook(original_file)
    ws = wb.active
    
    # 헤더 찾기
    headers = {}
    for col_idx, cell in enumerate(ws[1], 1):
        if cell.value:
            headers[cell.value] = col_idx
    
    game_id_col = headers.get('게임 ID')
    peak_col = headers.get('최대 동접자')
    rating_col = headers.get('SteamDB 평점')
    follower_col = headers.get('최근 7일 팔로워 증가량')
    
    # 1. 기존 게임 ID 수집 및 팔로워 데이터 업데이트
    existing_game_ids = set()
    updated_count = {'peak': 0, 'rating': 0, 'follower': 0}
    
    for row_idx in range(2, ws.max_row + 1):
        game_id = str(ws.cell(row_idx, game_id_col).value) if ws.cell(row_idx, game_id_col).value else None
        
        if game_id:
            existing_game_ids.add(game_id)
            
            # SteamDB 데이터 업데이트
            if game_id in steamdb_data:
                current_peak = ws.cell(row_idx, peak_col).value
                current_rating = ws.cell(row_idx, rating_col).value
                
                if not current_peak or str(current_peak).strip() in ['-', '']:
                    ws.cell(row_idx, peak_col).value = steamdb_data[game_id]['peak_players']
                    updated_count['peak'] += 1
                
                if not current_rating or str(current_rating).strip() in ['-', '']:
                    ws.cell(row_idx, rating_col).value = steamdb_data[game_id]['rating']
                    updated_count['rating'] += 1
            
            # 팔로워 데이터 업데이트
            if game_id in follower_data:
                current_follower = ws.cell(row_idx, follower_col).value
                if not current_follower or str(current_follower).strip() in ['-', '']:
                    ws.cell(row_idx, follower_col).value = follower_data[game_id]
                    updated_count['follower'] += 1
    
    wb.save(original_file.replace('.xlsx', '_temp.xlsx'))
    wb.close()
    
    # 2. 새 게임 ID 찾기 (SteamDB 팔로워 리스트에만 있는 것들)
    new_game_ids = []
    for gid in follower_data.keys():
        if gid not in existing_game_ids:
            new_game_ids.append(gid)
    
    print(f"\n[기존 게임 업데이트]")
    print(f"  최대 동접자: {updated_count['peak']}개")
    print(f"  SteamDB 평점: {updated_count['rating']}개")
    print(f"  팔로워 증가량: {updated_count['follower']}개")
    
    print(f"\n[새 게임 발견]")
    print(f"  총 {len(new_game_ids)}개의 새 게임 (SteamDB 팔로워 리스트에만 존재)")
    
    # 3. 새 게임들의 상세 정보 수집
    new_games_data = []
    if new_game_ids:
        print(f"\n{'='*80}")
        print(f"새 게임 {len(new_game_ids)}개 상세 정보 수집 중...")
        print(f"{'='*80}\n")
        
        for i, gid in enumerate(new_game_ids, 1):
            print(f"\n[{i}/{len(new_game_ids)}] {gid}")
            
            try:
                # 영문명
                page.goto(f"https://store.steampowered.com/app/{gid}/", wait_until="networkidle", timeout=30000)
                time.sleep(1)
                ne = page.query_selector('#appHubAppName, .apphub_AppName')
                name_en = ne.inner_text().strip() if ne else ''
                
                # 한국어 상세 정보
                gd = scrape_game_details(page, gid)
                gd['name_en'] = name_en or gd['name_kr']
                time.sleep(1)
                
                # 리뷰
                pr = scrape_reviews(page, gid, 'positive', 30)
                time.sleep(1)
                nr = scrape_reviews(page, gid, 'negative', 30)
                time.sleep(1)
                
                # SteamDB 데이터
                pp = steamdb_data.get(gid, {}).get('peak_players', '-') if steamdb_data else '-'
                sr = steamdb_data.get(gid, {}).get('rating', '-') if steamdb_data else '-'
                fg = follower_data.get(gid, '-')
                
                new_games_data.append(GameData(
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
                    peak_players=pp,
                    steamdb_rating=sr,
                    follower_gain_7d=fg
                ))
                print(f"  완료: {gd.get('name_kr','')}")
            except Exception as e:
                print(f"  오류: {e}")
    
    # 4. 최종 저장 (기존 데이터 + 새 게임 데이터)
    wb = openpyxl.load_workbook(original_file.replace('.xlsx', '_temp.xlsx'))
    ws = wb.active
    
    if new_games_data:
        print(f"\n새 게임 {len(new_games_data)}개를 Excel에 추가 중...")
        
        next_row = ws.max_row + 1
        for game in new_games_data:
            ws.cell(next_row, 1, game.revenue_tier)
            ws.cell(next_row, 2, game.game_id)
            ws.cell(next_row, 3, game.name_en)
            ws.cell(next_row, 4, game.name_kr)
            ws.cell(next_row, 5, game.price_original)
            ws.cell(next_row, 6, game.price_discount)
            ws.cell(next_row, 7, game.rating)
            ws.cell(next_row, 8, game.rating_count)
            ws.cell(next_row, 9, game.developer)
            ws.cell(next_row, 10, game.publisher)
            ws.cell(next_row, 11, game.release_date)
            ws.cell(next_row, 12, game.genres)
            ws.cell(next_row, 13, game.languages)
            ws.cell(next_row, 14, game.positive_reviews)
            ws.cell(next_row, 15, game.negative_reviews)
            ws.cell(next_row, 16, game.peak_players)
            ws.cell(next_row, 17, game.steamdb_rating)
            ws.cell(next_row, 18, game.follower_gain_7d)
            next_row += 1
    
    # 새 파일명 생성
    base_name = f"steam_new_releases_{year}_{month:02d}"
    new_file = f"./{base_name}(추가수집).xlsx"
    
    wb.save(new_file)
    wb.close()
    
    # 임시 파일 삭제
    import os
    temp_file = original_file.replace('.xlsx', '_temp.xlsx')
    if os.path.exists(temp_file):
        os.remove(temp_file)
    
    print(f"\n{'='*80}")
    print(f"[최종 결과]")
    print(f"  기존 게임 업데이트: {sum(updated_count.values())}개 필드")
    print(f"  새 게임 추가: {len(new_games_data)}개")
    print(f"  총 게임 수: {len(existing_game_ids) + len(new_games_data)}개")
    print(f"\n✅ 저장 완료: {new_file}")
    print(f"{'='*80}")



def main_incremental(year: int, month: int, steamdb_limit: int = 100):
    """
    부족한 데이터만 추가 수집
    """
    file_path = f"./steam_new_releases_{year}_{month:02d}.xlsx"
    
    # 1. 파일 존재 확인
    if not os.path.exists(file_path):
        print(f"❌ 파일 없음: {file_path}")
        print("전체 크롤링을 먼저 실행하세요.")
        return
    
    # 2. 부족한 데이터 확인
    check_result = check_missing_data(file_path)
    if not check_result:
        print("❌ 파일 분석 실패")
        return
    
    if not check_result['needs_steamdb'] and not check_result['needs_follower']:
        print("\n✅ 모든 데이터가 충분합니다. 추가 수집 불필요.")
        return
    
    # 3. Chrome 준비
    chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    chrome_profile = r"C:\chrome_debug_profile"
    
    print(f"\n{'='*80}")
    print("Chrome 디버깅 모드 준비")
    print(f"{'='*80}\n")
    
    try:
        subprocess.run(["taskkill", "/F", "/IM", "chrome.exe"], 
                      capture_output=True, timeout=5)
        time.sleep(1)
    except:
        pass
    
    chrome_process = subprocess.Popen([
        chrome_path,
        "--remote-debugging-port=9222",
        f"--user-data-dir={chrome_profile}"
    ])
    print(f"✅ Chrome 실행됨 (PID: {chrome_process.pid})")
    time.sleep(10)
    
    # 4. 데이터 수집
    steamdb_data = {}
    follower_data = {}
    
    with sync_playwright() as p:
        try:
            browser = p.chromium.connect_over_cdp("http://localhost:9222")
            print("✅ Chrome 연결 성공\n")
            
            contexts = browser.contexts
            if contexts:
                context = contexts[0]
                pages = context.pages
                page = pages[0] if pages else context.new_page()
            else:
                context = browser.new_context()
                page = context.new_page()
            
            # SteamDB 데이터 수집
            if check_result['needs_steamdb']:
                print("\n[추가 수집] SteamDB 데이터 (최대 동접자 & 평점)")
                steamdb_data = scrape_steamdb_data(page, limit=steamdb_limit)
            
            # 팔로워 데이터 수집
            if check_result['needs_follower']:
                print("\n[추가 수집] SteamDB 팔로워 데이터")
                follower_data = scrape_steamdb_followers(page, limit=steamdb_limit)
            
            # 5. 병합 및 저장
            merge_and_save(file_path, page, steamdb_data, follower_data, year, month)
            
        except Exception as e:
            print(f"❌ 오류: {e}")
        finally:
            browser.close()
            chrome_process.terminate()
            print("\n✅ 완료")


if __name__ == "__main__":
    from datetime import datetime
    
    cd = datetime.now()
    y = cd.year
    m = cd.month - 1
    if m <= 0:
        m, y = 12, y - 1
    
    main_incremental(y, m, steamdb_limit=100)
