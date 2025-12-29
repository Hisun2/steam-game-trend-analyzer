# -*- coding: utf-8 -*-
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment
import os
import re
import json
from typing import Optional, Dict, List
import time
from anthropic import Anthropic
from dotenv import load_dotenv


# --------[초기 설정]----------- #
# PERFORMANCE = '긍정' 
PERFORMANCE = '부정' 

EXCEL_PATH =  f"C:/Users/EC21RNC/works/.venv/src/game_trend/steam_2025_10_classified.xlsx"

# ----------------------------- #

def parse_review_response(response: str) -> Optional[Dict[str, List[str]]]:
    """
    Claude API 응답에서 키워드별 리뷰 분류 결과를 파싱합니다.
    형식: {"keyword_1": ["리뷰1", "리뷰2", ...], "keyword_2": ["리뷰1", "리뷰2", ...], ...}
    """
    try:
        # JSON 코드 블록이 있는 경우 추출
        json_match = re.search(r'```(?:json)?\s*(\{.*?\})\s*```', response, re.DOTALL)
        if json_match:
            json_str = json_match.group(1)
        else:
            # 코드 블록이 없으면 전체 응답에서 JSON 부분만 추출
            json_match = re.search(r'\{.*\}', response, re.DOTALL)
            if json_match:
                json_str = json_match.group(0)
            else:
                json_str = response.strip()
        
        # JSON 파싱
        result = json.loads(json_str)
        if isinstance(result, dict):
            return result
        else:
            return None
    except json.JSONDecodeError as e:
        print(f"  JSON 파싱 오류: {e}")
        print(f"  응답 내용: {response[:200]}...")
        return None
    except Exception as e:
        print(f"  파싱 오류: {e}")
        return None


def classify_reviews_with_claude(
    client: Anthropic,
    reviews_text: str,
    performance: str = "긍정",
    model: str = "claude-haiku-4-5-20251001"
) -> Optional[Dict[str, List[str]]]:
    """
    Claude API를 호출하여 리뷰를 키워드별로 분류합니다.
    
    Args:
        client: Anthropic 클라이언트 객체
        reviews_text: "/"로 구분된 리뷰 문자열
        performance: 평가 유형 ('긍정', '부정 등)
        model: 사용할 Claude 모델명
    
    Returns:
        키워드별 리뷰 분류 결과 딕셔너리
    """
    # performance 값에 따른 평가 표현 매핑
    performance_map = {
        "긍정": "긍정적인 평가가 등장하면",
        "부정": "부정적인 평가가 등장하면"
    }

    performance_map2 = {
        "긍정": "부정적인 평가는 ",
        "부정": "긍정적인 평가는 "
    }
    
    # performance 값에 따른 예시 케이스 매핑
    examples_map = {
        "긍정": """예시1: 
{{"전작 계승" : ["Perfectly captures what made the original great while fixing all the annoying parts. The core gameplay loop is still addictive as hell, but now without the tedious grind. This is how you do a spiritual successor.", "They kept everything fans loved about the first game and cut out all the BS. Combat feels familiar but improved, progression is way better. Shows the devs actually understand what made the original special.", "EARLY ACCESS REVIEW As a long-time fan of the series, this is exactly what I wanted. Same core mechanics and atmosphere, but modernized and polished. Finally gets the sequel treatment it deserves after all these years."]}} """,
        
        "부정": """예시1: 
{{"가격정책": ["The game is fun but $40 for early access is way too steep. Should be $20-25 max given the current content. Hard to recommend at this price point.", "Love the gameplay but the monetization is getting ridiculous. Battle pass plus $15 cosmetics? Pick one, not both. Feels greedy for an indie title.", "Would be 10/10 but they're charging full AAA price for half the content. Wait for a sale unless you have money to burn. Not worth $60 in its current state."]}} """
    }
    
    performance_text = performance_map.get(performance, f"{performance} 평가가 등장하면")
    performance_text2 = performance_map2.get(performance, f"{performance} 평가가 등장하면")
    examples_text = examples_map.get(performance, examples_map["긍정"])  # 기본값은 긍정 예시
    
    prompt = f"""다음은 Steam 리뷰들입니다. 각 리뷰는 "/"로 구분되며, {performance_text} 

{{"keyword_1": ["리뷰1", "리뷰2", ... ], "keyword_2": ["리뷰1", "리뷰2", ... ],...}}으로 출력 받고싶어. 

(*) 단, 반대로 {performance_text2} 무시할 것.

{examples_text}

리뷰들:
{reviews_text or ""}

위 리뷰들을 키워드별로 분류하여 JSON 형식으로 출력해주세요."""
    
    try:
        message = client.messages.create(
            model=model,
            max_tokens=8000,
            messages=[
                {
                    "role": "user",
                    "content": prompt
                }
            ]
        )
        
        response_text = message.content[0].text
        result = parse_review_response(response_text)
        
        return result
    
    except Exception as e:
        print(f"  Claude API 호출 오류: {e}")
        return None


def save_excel_file(
    df: pd.DataFrame,
    output_path: str,
    review_column: str
):
    """
    DataFrame을 Excel 파일로 저장합니다.
    
    Args:
        df: 저장할 DataFrame
        output_path: 출력 파일 경로
        review_column: 리뷰 컬럼명 (칼럼 순서 재정렬용)
    """
    # 칼럼 순서 재정렬: 리뷰 컬럼 뒤에 '리뷰_키워드_분류' 배치
    cols = df.columns.tolist()
    if review_column in cols:
        review_idx = cols.index(review_column)
        # '리뷰_키워드_분류' 제거 후 리뷰 컬럼 뒤에 삽입
        cols = [c for c in cols if c != '리뷰_키워드_분류']
        cols.insert(review_idx + 1, '리뷰_키워드_분류')
        df = df[cols]
    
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


def classify_excel_reviews(
    excel_path: str,
    api_key: str,
    output_path: Optional[str] = None,
    performance: str = "긍정",
    model: str = "claude-3-5-sonnet-20241022",
    delay: float = 1.0
):
    """
    Excel 파일을 읽어서 각 게임의 리뷰를 키워드별로 분류하고 결과를 저장합니다.
    
    Args:
        excel_path: 입력 Excel 파일 경로
        api_key: Anthropic API 키
        output_path: 출력 Excel 파일 경로 (None이면 입력 파일과 같은 경로에 저장)
        performance: 평가 유형 ('긍정', 'Best', 'Worst' 등)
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
    
    # performance 값에 따른 컬럼명 매핑
    column_map = {
        "긍정": "긍정평가_TOP30",
        "Best": "긍정평가_TOP30",
        "Worst": "부정평가_TOP30",
        "부정": "부정평가_TOP30"
    }
    
    review_column = column_map.get(performance, "긍정평가_TOP30")
    
    # NaN 값 제거
    initial_count = len(df)
    df = df.dropna(subset=[review_column])
    dropped_count = initial_count - len(df)
    if dropped_count > 0:
        print(f"NaN 값인 {dropped_count}개 행 제거됨")
    print(f"처리할 행 수: {len(df)}개\n")
    
    # 필요한 칼럼 확인
    required_columns = [review_column]
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        print(f"필요한 칼럼이 없습니다: {missing_columns}")
        print(f"현재 칼럼: {df.columns.tolist()}")
        return
    
    # 결과 칼럼 초기화
    df['리뷰_키워드_분류'] = None
    
    # 출력 경로 설정
    if output_path is None:
        base_name = os.path.splitext(excel_path)[0]
        if performance == '긍정':
            x = 'Best'
        elif performance == '부정':
            x = 'Worst'
        output_path = f"{base_name}_review_{x}.xlsx"
    
    # Claude API 클라이언트 생성
    client = Anthropic(api_key=api_key)
    
    # 각 행에 대해 리뷰 분류 수행
    print(f"{'='*80}")
    print("리뷰 분류 시작")
    print(f"{'='*80}\n")
    
    processed_count = 0  # 처리된 행 수 추적
    
    for idx, row in df.iterrows():
        reviews_raw = str(row.get(review_column, '') or '')
        
        # "EARLY ACCESS REVIEW"를 "/"로 replace
        reviews_text = reviews_raw.replace("EARLY ACCESS REVIEW", "/")
        
        # 빈 값 체크
        if not reviews_text or reviews_text.strip() == '':
            print(f"[{idx + 1}/{len(df)}] 리뷰 데이터 없음 - 건너뜀\n")
            df.at[idx, '리뷰_키워드_분류'] = ''
            continue
        
        print(f"[{idx + 1}/{len(df)}] 리뷰 처리 중...")
        print(f"  리뷰 길이: {len(reviews_text)} 문자")
        
        result = classify_reviews_with_claude(
            client=client,
            reviews_text=reviews_text,
            performance=performance,
            model=model
        )
        
        # 결과를 JSON 문자열로 저장
        if result:
            result_json = json.dumps(result, ensure_ascii=False, indent=2)
            df.at[idx, '리뷰_키워드_분류'] = result_json
            keyword_count = len(result)
            print(f"  결과: {keyword_count}개 키워드로 분류됨\n")
        else:
            df.at[idx, '리뷰_키워드_분류'] = ''
            print(f"  결과: 분류 실패\n")
        
        processed_count += 1
        
        # 5개마다 중간 저장
        if processed_count % 5 == 0:
            print(f"\n{'='*80}")
            print(f"중간 저장 ({processed_count}개 처리 완료)")
            print(f"{'='*80}\n")
            save_excel_file(df, output_path, review_column)
            print()
        
        # API 호출 간 대기 (Rate limit 방지)
        if delay > 0 and idx < len(df) - 1:
            time.sleep(delay)
    
    # 최종 저장 (마지막 5개 단위가 아닌 경우)
    if processed_count % 5 != 0:
        print(f"\n{'='*80}")
        print(f"최종 저장 ({processed_count}개 처리 완료)")
        print(f"{'='*80}\n")
        save_excel_file(df, output_path, review_column)


def main():
    """
    메인 실행 함수
    
    사용법:
        python [2]GT_review.py [입력파일경로] [긍정|부정]
        
    예시:
        python [2]GT_review.py data/steam_nextfest_mostplayed_20251128_classified.xlsx 긍정
        python [2]GT_review.py data/steam_nextfest_mostplayed_20251128_classified.xlsx 부정
    """
    import sys
    
    CLAUDE_MODEL = "claude-haiku-4-5-20251001"
    
    # 커맨드라인 인자로 파일 경로와 분석 타입 받기
    if len(sys.argv) > 1:
        excel_path = sys.argv[1]
        performance = sys.argv[2] if len(sys.argv) > 2 else '긍정'
        print(f"📁 입력 파일: {excel_path}")
        print(f"📊 분석 타입: {performance}")
    else:
        print("❌ 사용법: python [2]GT_review.py [파일경로] [긍정|부정]")
        print("예시: python [2]GT_review.py data/steam_nextfest_classified.xlsx 긍정")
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
        return
    
    # 모델 선택 
    model = CLAUDE_MODEL
    
    # API 호출 간 대기 시간 (초) - Rate limit 방지
    delay = 1.0
    
    # 실행
    classify_excel_reviews(
        excel_path=excel_path,
        api_key=api_key,
        output_path=None,  # None이면 자동으로 _review.xlsx 추가
        performance=performance,
        model=model,
        delay=delay
    )


if __name__ == "__main__":
    main()

