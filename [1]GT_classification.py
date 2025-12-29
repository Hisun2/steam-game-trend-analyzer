# -*- coding: utf-8 -*-
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment
import os
import re
from typing import Optional, Tuple
import time
from anthropic import Anthropic
from dotenv import load_dotenv


def parse_genre_response(response: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Claude API 응답에서 핵심장르와 하위장르를 파싱합니다.
    형식: <main>장르1</main>, <sub>장르2</sub>
    """
    main_genre = None
    sub_genre = None
    
    # <main>...</main> 태그에서 핵심장르 추출
    main_match = re.search(r'<main>(.*?)</main>', response)
    if main_match:
        main_genre = main_match.group(1).strip()
    
    # <sub>...</sub> 태그에서 하위장르 추출
    sub_match = re.search(r'<sub>(.*?)</sub>', response)
    if sub_match:
        sub_genre = sub_match.group(1).strip()
    
    return main_genre, sub_genre


def classify_genre_with_claude(
    client: Anthropic,
    game_name_kr: str,
    game_name_en: str,
    tags: str,
    model: str = "claude-3-5-sonnet-20241022"
) -> Tuple[Optional[str], Optional[str]]:
    """
    Claude API를 호출하여 게임의 장르를 분류합니다.
    
    Args:
        client: Anthropic 클라이언트 객체
        game_name_kr: 게임명(한국어)
        game_name_en: 게임명(영문)
        tags: 장르/태그 문자열
        model: 사용할 Claude 모델명
    
    Returns:
        (핵심장르, 하위장르) 튜플
    """
    prompt = """### 프롬프트

> **[역할]**

> 너는 게임 장르 데이터를 보고 장르를 정규화 및 분류해야해. 주어진 '게임명'과 '원문 태그 리스트'를 보고 가장 핵심 장르(Main)와 하위 장르(Sub)를 하나씩 선정해야해.

핵심 장르 목록:  [

    "RPG (롤플레잉, JRPG, SRPG)",

    "액션 (Action)",

    "슈팅 (FPS, TPS, 탄막 슈팅)",

    "시뮬레이션 (Sim)",

    "전략 (RTS, 턴제 전략)",

    "어드벤처",

    "스포츠 / 레이싱",

    "퍼즐 / 보드게임",

    "대전 격투"], 

하위 장르 목록: [

    "로그라이크 / 로그라이트",

    "소울라이크 / 메트로배니아",

    "오픈 월드 / 샌드박스",

    "생존 (Survival) / 공포 (Horror)",

    "배틀로얄 / MOBA",

    "타워 디펜스 / 덱빌딩 (카드 배틀)",

    "플랫포머 (점프 액션)",

    "방치형 (아이들러, 클리커)",

    "익스트랙션 슈터",

    "비주얼 노벨 / 인터랙티브 무비",

    "건설 / 경영",

    "핵 앤 슬래시",

    "던전 크롤러",

    "협동 (Co-op)"

]

>

> **[분류 규칙 - 매우 중요]**

> 1. 반드시 내가 제공한 '원문 태그' 안에 있는 단어만을 참고해라.

> 2. **선정 우선순위:**

>    - 1순위(Main): 게임의 뼈대가 되는 시스템 (RPG, FPS, 시뮬레이션, 전략, 퍼즐, 액션 등)

>    - 2순위(Sub): 게임의 구체적 특성 (로그라이크, 오픈 월드, 공포, 타워 디펜스, 배틀로얄 등)

> 3. **배제할 장르 기준 (노이즈):** 아래 태그들은 장르라고 할 수 없음.

>    - 그래픽/시점: 2D, 3D, 픽셀, 탑다운, 1인칭, 3인칭

>    - 플레이 모드: 싱글, 멀티, PvP, 온라인

>    - 분위기/기타: 인디, 앞서 해보기, 귀여운, 풍부한 스토리, 유머, 1990년대

> 4. **결과물:** 반드시 "<main>장르1</main>, <sub>장르2</sub>" 형태로만 출력해.

>

> **[예시]**

> - 입력: "RPG, 픽셀 그래픽, 싱글 플레이어, 턴제 전투"

> - 출력: <main>RPG</main>, <sub>턴제 전략</sub> (O) / <main>픽셀</main>, <sub>싱글</sub> (X)

1.  **필터링:** 3번에 노이즈에 해당하는 단어는 아무리 태그 목록의 맨 앞에 있어도 **절대 장르로 선정하지 않는다.**

      * *(예시: '픽셀 그래픽'이 처음에 등장해도 무시)*

2.  **예외 처리:** 만약 입력에 노이즈밖에 없다면, '-'으로 출력한다.

---

게임명(한국어): {game_name_kr}
게임명(영문): {game_name_en}
원문 태그 리스트: {tags}

위 정보를 바탕으로 핵심장르와 하위장르를 분류해주세요.""".format(
        game_name_kr=game_name_kr or "",
        game_name_en=game_name_en or "",
        tags=tags or ""
    )
    
    try:
        message = client.messages.create(
            model=model,
            max_tokens=1024,
            messages=[
                {
                    "role": "user",
                    "content": prompt
                }
            ]
        )
        
        response_text = message.content[0].text
        main_genre, sub_genre = parse_genre_response(response_text)
        
        return main_genre, sub_genre
    
    except Exception as e:
        print(f"  Claude API 호출 오류: {e}")
        return None, None


def classify_excel_genres(
    excel_path: str,
    api_key: str,
    output_path: Optional[str] = None,
    model: str = "claude-3-5-sonnet-20241022",
    delay: float = 1.0
):
    """
    Excel 파일을 읽어서 각 게임의 장르를 분류하고 결과를 저장합니다.
    
    Args:
        excel_path: 입력 Excel 파일 경로
        api_key: Anthropic API 키
        output_path: 출력 Excel 파일 경로 (None이면 입력 파일과 같은 경로에 저장)
        model: 사용할 Claude 모델명
        delay: API 호출 간 대기 시간(초)
    """
    print(f"\n{'='*80}")
    print(f"Excel 파일 읽기: {excel_path}")
    print(f"{'='*80}\n")
    
    # Excel 파일 읽기
    try:
        df = pd.read_excel(excel_path)
        print(f"총 {len(df)}개 행 로드 완료")
        print(f"칼럼: {df.columns.tolist()}\n")
    except Exception as e:
        print(f"Excel 파일 읽기 오류: {e}")
        return
    
    # 필요한 칼럼 확인
    required_columns = ['게임명_영문', '게임명_한국어', '장르/태그']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        print(f"필요한 칼럼이 없습니다: {missing_columns}")
        print(f"현재 칼럼: {df.columns.tolist()}")
        return
    
    # 결과 칼럼 초기화
    df['핵심장르'] = None
    df['하위장르'] = None
    
    # Claude API 클라이언트 생성
    client = Anthropic(api_key=api_key)
    
    # 각 행에 대해 장르 분류 수행
    print(f"{'='*80}")
    print("장르 분류 시작")
    print(f"{'='*80}\n")
    
    for idx, row in df.iterrows():
        game_name_en = str(row.get('게임명_영문', '') or '')
        game_name_kr = str(row.get('게임명_한국어', '') or '')
        tags = str(row.get('장르/태그', '') or '')
        
        print(f"[{idx + 1}/{len(df)}] {game_name_kr or game_name_en}")
        print(f"  태그: {tags[:100]}...")
        
        main_genre, sub_genre = classify_genre_with_claude(
            client=client,
            game_name_kr=game_name_kr,
            game_name_en=game_name_en,
            tags=tags,
            model=model
        )
        
        df.at[idx, '핵심장르'] = main_genre if main_genre else ''
        df.at[idx, '하위장르'] = sub_genre if sub_genre else ''
        
        print(f"  결과: 핵심장르={main_genre}, 하위장르={sub_genre}\n")
        
        # API 호출 간 대기 (Rate limit 방지)
        if delay > 0 and idx < len(df) - 1:
            time.sleep(delay)
    
    # 칼럼 순서 재정렬: '장르/태그' 앞에 '핵심장르', '하위장르' 배치
    cols = df.columns.tolist()
    if '장르/태그' in cols:
        genre_idx = cols.index('장르/태그')
        # '핵심장르', '하위장르' 제거 후 '장르/태그' 앞에 삽입
        cols = [c for c in cols if c not in ['핵심장르', '하위장르']]
        cols.insert(genre_idx, '핵심장르')
        cols.insert(genre_idx + 1, '하위장르')
        df = df[cols]
    
    # 출력 경로 설정
    from datetime import datetime
    DATE = datetime.now().strftime("%Y_%m")

    if output_path is None:
        # base_name = os.path.splitext(excel_path)[0]
        output_path = f"./data/steam_{DATE}_classified.xlsx"
    
    # Excel 파일로 저장
    print(f"\n{'='*80}")
    print(f"결과 저장: {output_path}")
    print(f"{'='*80}\n")
    
    try:
        # openpyxl 엔진을 사용하여 스타일 유지
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Sheet1')
            
            # 워크시트 스타일 설정
            worksheet = writer.sheets['Sheet1']
            
            # 헤더 스타일 적용
            for col_num, col_name in enumerate(df.columns, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center')
            
            # 열 너비 자동 조정
            for col_num, col_name in enumerate(df.columns, 1):
                max_length = max(
                    df[col_name].astype(str).apply(len).max(),
                    len(str(col_name))
                )
                worksheet.column_dimensions[openpyxl.utils.get_column_letter(col_num)].width = min(max_length + 2, 50)
        
        print(f"✅ 저장 완료: {output_path}")
        print(f"   총 {len(df)}개 행 처리됨")
        
    except Exception as e:
        print(f"❌ 저장 오류: {e}")


def main():
    """
    메인 실행 함수
    
    사용법:
        python [1]GT_classification.py [입력파일경로]
        
    예시:
        python [1]GT_classification.py data/steam_nextfest_mostplayed_20251128.xlsx
        python [1]GT_classification.py data/steam_new_releases_2025_10.xlsx
    """
    import sys
    import glob
    
    CLAUDE_MODEL = "claude-sonnet-4-5-20250929"
    
    # 커맨드라인 인자로 파일 경로 받기
    if len(sys.argv) > 1:
        excel_path = sys.argv[1]
        print(f"📁 입력 파일: {excel_path}")
    else:
        # 기본값: data 폴더에서 가장 최근 파일 자동 선택
        data_files = glob.glob("data/steam_*.xlsx")
        if data_files:
            # 수정 시간 기준 최신 파일
            excel_path = max(data_files, key=os.path.getmtime)
            print(f"⚠️  인자 없음 - 최신 파일 자동 선택: {excel_path}")
            print(f"💡 사용법: python [1]GT_classification.py [파일경로]\n")
        else:
            print("❌ data/ 폴더에 Excel 파일이 없습니다.")
            print("사용법: python [1]GT_classification.py data/your_file.xlsx")
            return
    
    # 파일 존재 확인
    if not os.path.exists(excel_path):
        print(f"❌ 파일을 찾을 수 없습니다: {excel_path}")
        return
    
    # .env 파일에서 API 키 읽기
    load_dotenv()
    api_key = os.getenv("CLAUDE_API_KEY")
    if not api_key:
        print("⚠️  CLAUDE_API_KEY를 .env 파일에서 찾을 수 없습니다.")
        print("💡 .env 파일을 생성하거나 환경변수를 설정하세요.")
        return
    
    # 모델 선택 
    model = CLAUDE_MODEL
    
    # API 호출 간 대기 시간 (초) - Rate limit 방지
    delay = 1.0
    
    # 실행
    classify_excel_genres(
        excel_path=excel_path,
        api_key=api_key,
        output_path=None,  # None이면 자동으로 _classified.xlsx 추가
        model=model,
        delay=delay
    )


if __name__ == "__main__":
    main()

