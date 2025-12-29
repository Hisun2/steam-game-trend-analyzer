def scrape_steamdb_followers(page: Page, limit: Optional[int] = None) -> dict:
    url = "https://steamdb.info/stats/trendingfollowers/"
    print(f"\n{'='*80}\nSteamDB 팔로워 크롤링\n{'='*80}\nURL: {url}")
    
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
