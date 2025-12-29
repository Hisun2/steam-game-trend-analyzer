# -*- coding: utf-8 -*-
import pandas as pd
import json
import os
import time
from typing import List, Dict, Optional
from anthropic import Anthropic
from dotenv import load_dotenv

def summarize_reviews_with_claude(
    client: Anthropic,
    review_list: List[str],
    keyword: str,
    model: str = "claude-haiku-4-5-20251001"
) -> Optional[str]:
    """
    Claude API를 호출하여 리뷰 리스트를 요약/발췌하여 대표 리뷰를 생성합니다.
    
    Args:
        client: Anthropic 클라이언트 객체
        review_list: 요약할 리뷰 리스트
        keyword: 해당 키워드 (컨텍스트 제공용)
        model: 사용할 Claude 모델명
    
    Returns:
        요약/발췌된 대표 리뷰 문자열
    """
    if not review_list or len(review_list) == 0:
        return ''
    
    # 리뷰들을 하나의 문자열로 결합
    reviews_text = '\n'.join([f"- {review}" for review in review_list])
    
    prompt = f"""다음은 Steam 게임 리뷰들입니다. 이 리뷰들은 모두 "{keyword}"라는 키워드와 관련된 내용입니다.

리뷰들:
{reviews_text}

위 리뷰들의 핵심 내용을 요약하고 하나의 대표 리뷰를 소괄호로 발췌해주세요. 
- 리뷰들의 공통된 평가 포인트를 반영하세요
- 간결하고 명확하게 작성하세요 (1문장)
- 대표 리뷰는 실제 리뷰 텍스트를 그대로 발췌하세요

예시1: 
"1편의 장점을 잘 살렸다는 기대감 
 (""I will start by saying I enjoyed the first Outer Worlds..."")"
예시2: 
"70달러라는 높은 가격 대비 가치 의문 
 (""Imagine buying the game for $70 then..."")"

대표 리뷰:"""
    
    try:
        message = client.messages.create(
            model=model,
            max_tokens=500,
            messages=[
                {
                    "role": "user",
                    "content": prompt
                }
            ]
        )
        
        response_text = message.content[0].text.strip()
        return response_text
    
    except Exception as e:
        print(f"  Claude API 호출 오류: {e}")
        # 오류 발생 시 첫 번째 리뷰 반환
        return review_list[0] if review_list else ''


def save_expanded_data(
    expanded_rows: List[Dict],
    output_path: str,
    original_df: pd.DataFrame,
    game_name_to_id: Dict[str, int]
):
    """
    확장된 데이터를 Excel 파일로 저장합니다 (누적 저장).
    
    Args:
        expanded_rows: 저장할 확장된 행 데이터 리스트
        output_path: 출력 파일 경로
        original_df: 원본 DataFrame (순위 계산용)
        game_name_to_id: 게임명별 고유 ID 매핑
    """
    if not expanded_rows:
        return
    
    # 확장된 데이터프레임 생성
    expanded_df = pd.DataFrame(expanded_rows)
    
    # 각 게임별로 빈도 순으로 정렬하여 순위 부여
    expanded_df['순위'] = expanded_df.groupby('_game_index')['빈도'].rank(
        method='first', 
        ascending=False
    ).astype(int)
    
    # 임시 칼럼 제거
    expanded_df = expanded_df.drop(columns=['_game_index'])
    
    # 최종 칼럼 순서: game_id, 게임명, 순위, 핵심 키워드, 빈도, 내용 요약 및 대표 리뷰 (발췌)
    final_cols = ['game_id', '게임명', '순위', '핵심 키워드', '빈도', '내용 요약 및 대표 리뷰 (발췌)']
    
    # 기존 파일이 있으면 읽어서 병합
    if os.path.exists(output_path):
        try:
            existing_df = pd.read_excel(output_path, engine='openpyxl')
            # 기존 데이터에 game_id가 없으면 추가
            if 'game_id' not in existing_df.columns:
                existing_df['game_id'] = existing_df['게임명'].map(game_name_to_id).fillna(0)
            
            # 기존 데이터와 새 데이터 병합
            expanded_df = pd.concat([existing_df, expanded_df], ignore_index=True)
            # 게임명별로 순위 재계산을 위해 _game_index 재생성
            # 원본 DataFrame의 인덱스를 기반으로 매핑
            game_name_to_index = {}
            for orig_idx, row in original_df.iterrows():
                game_name = str(row.get('게임명_한국어', '') or '')
                if game_name not in game_name_to_index:
                    game_name_to_index[game_name] = orig_idx
            
            # 게임명을 기반으로 _game_index 재생성
            expanded_df['_game_index'] = expanded_df['게임명'].map(game_name_to_index).fillna(-1)
            
            # 각 게임별로 빈도 순으로 정렬하여 순위 재부여
            expanded_df['순위'] = expanded_df.groupby('_game_index')['빈도'].rank(
                method='first', 
                ascending=False
            ).astype(int)
            
            expanded_df = expanded_df.drop(columns=['_game_index'])
            
            # game_id가 없는 경우 다시 매핑
            if 'game_id' not in expanded_df.columns or expanded_df['game_id'].isna().any():
                expanded_df['game_id'] = expanded_df['게임명'].map(game_name_to_id).fillna(0)
        except Exception as e:
            print(f"  기존 파일 읽기 오류 (새로 생성): {e}")
    
    # 필요한 칼럼만 선택
    available_cols = [col for col in final_cols if col in expanded_df.columns]
    expanded_df = expanded_df[available_cols]
    
    # 순위 순으로 정렬 (game_id, 순위 순)
    expanded_df = expanded_df.sort_values(['game_id', '순위'])
    
    try:
        expanded_df.to_excel(output_path, index=False, engine='openpyxl')
        print(f"✅ 저장 완료: {output_path}")
        print(f"   총 {len(expanded_df)}개 행 저장됨")
        
    except Exception as e:
        print(f"❌ 저장 오류: {e}")


def expand_keyword_classification(
    excel_path: str,
    api_key: str,
    model: str,
    output_path: str = None,
    delay: float = 1.0
):
    """
    Excel 파일의 '리뷰_키워드_분류' 칼럼을 파싱하여 
    각 키워드별로 레코드를 확장하고 '핵심 키워드', '빈도', '순위', '대표 리뷰' 칼럼을 추가합니다.
    
    Args:
        excel_path: 입력 Excel 파일 경로
        api_key: Anthropic API 키
        output_path: 출력 Excel 파일 경로 (None이면 자동 생성)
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
    required_columns = ['리뷰_키워드_분류', '게임명_한국어', '평가']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        print(f"❌ 필요한 칼럼이 없습니다: {missing_columns}")
        print(f"현재 칼럼: {df.columns.tolist()}")
        return
    
    # 게임명별 고유 ID 매핑 생성
    game_name_to_id = {}
    game_id_counter = 1
    for idx, row in df.iterrows():
        game_name = str(row.get('게임명_한국어', '') or '')
        if game_name and game_name not in game_name_to_id:
            game_name_to_id[game_name] = game_id_counter
            game_id_counter += 1
    
    print(f"총 {len(game_name_to_id)}개 고유 게임 식별됨\n")
    
    # 출력 경로 설정
    if output_path is None:
        base_name = os.path.splitext(excel_path)[0]
        output_path = f"{base_name}_counts.xlsx"
    
    # Claude API 클라이언트 생성
    client = Anthropic(api_key=api_key)
    
    # 결과를 저장할 리스트
    expanded_rows = []
    processed_keyword_count = 0  # 처리된 키워드 수 추적
    
    print(f"{'='*80}")
    print("키워드 분류 데이터 확장 및 리뷰 요약 시작")
    print(f"{'='*80}\n")
    
    # 각 행에 대해 처리
    for idx, row in df.iterrows():
        classification_str = str(row.get('리뷰_키워드_분류', '') or '')
        
        # 빈 값 체크
        if not classification_str or classification_str.strip() == '':
            print(f"[{idx + 1}/{len(df)}] 리뷰_키워드_분류 데이터 없음 - 건너뜀")
            continue
        
        # JSON 문자열 파싱
        try:
            classification_dict = json.loads(classification_str)
            
            if not isinstance(classification_dict, dict):
                print(f"[{idx + 1}/{len(df)}] 딕셔너리 형식이 아님 - 건너뜀")
                continue
            
            # 게임명과 평가 정보 저장
            game_name = str(row.get('게임명_한국어', '') or '')
            rating = str(row.get('평가', '') or '')
            
            # 각 키워드에 대해 레코드 생성
            keyword_count = 0
            for keyword, review_list in classification_dict.items():
                # 빈도 설정 (리뷰 리스트의 길이)
                if isinstance(review_list, list) and len(review_list) > 0:
                    frequency = len(review_list)
                    
                    # LLM을 사용하여 대표 리뷰 요약/발췌
                    print(f"  [{idx + 1}/{len(df)}] 키워드 '{keyword}' 리뷰 요약 중... ({frequency}개 리뷰)")
                    representative_review = summarize_reviews_with_claude(
                        client=client,
                        review_list=review_list,
                        keyword=keyword,
                        model=model
                    )
                    
                    # API 호출 간 대기 (Rate limit 방지)
                    if delay > 0:
                        time.sleep(delay)
                else:
                    frequency = 0
                    representative_review = ''
                
                expanded_rows.append({
                    'game_id': game_name_to_id.get(game_name, 0),
                    '게임명': game_name,
                    '평가': rating,
                    '핵심 키워드': keyword,
                    '빈도': frequency,
                    '내용 요약 및 대표 리뷰 (발췌)': representative_review,
                    '_game_index': idx  # 순위 계산을 위한 임시 칼럼
                })
                keyword_count += 1
                processed_keyword_count += 1
                
                # 5개 키워드마다 중간 저장
                if processed_keyword_count % 5 == 0:
                    print(f"\n{'='*80}")
                    print(f"중간 저장 ({processed_keyword_count}개 키워드 처리 완료)")
                    print(f"{'='*80}\n")
                    save_expanded_data(expanded_rows, output_path, df, game_name_to_id)
                    expanded_rows = []  # 저장 후 리스트 초기화
                    print()
            
            print(f"[{idx + 1}/{len(df)}] {keyword_count}개 키워드로 확장 및 요약 완료\n")
            
        except json.JSONDecodeError as e:
            print(f"[{idx + 1}/{len(df)}] JSON 파싱 오류: {e}")
            print(f"  데이터: {classification_str[:100]}...")
            continue
        except Exception as e:
            print(f"[{idx + 1}/{len(df)}] 처리 오류: {e}")
            continue
    
    # 남은 데이터 최종 저장
    if expanded_rows:
        print(f"\n{'='*80}")
        print(f"최종 저장 ({processed_keyword_count}개 키워드 처리 완료)")
        print(f"{'='*80}\n")
        save_expanded_data(expanded_rows, output_path, df, game_name_to_id)
    
    print(f"\n{'='*80}")
    print(f"전체 처리 완료: 총 {processed_keyword_count}개 키워드 처리됨")
    print(f"{'='*80}\n")


def main():
    """
    메인 실행 함수
    
    사용법:
        python [3]GT_reivew_2.py [입력파일경로]
        
    예시:
        python [3]GT_reivew_2.py data/steam_nextfest_classified_review_Best.xlsx
        python [3]GT_reivew_2.py data/steam_nextfest_classified_review_Worst.xlsx
    """
    import sys
    import glob
    
    CLAUDE_MODEL = "claude-haiku-4-5-20251001"
    
    # 커맨드라인 인자로 파일 경로 받기
    if len(sys.argv) > 1:
        excel_path = sys.argv[1]
        print(f"📁 입력 파일: {excel_path}")
    else:
        # 기본값: data 폴더에서 _review_Best/Worst 파일 자동 선택
        review_files = glob.glob("data/*_review_Best.xlsx") + glob.glob("data/*_review_Worst.xlsx")
        if review_files:
            # 수정 시간 기준 최신 파일
            excel_path = max(review_files, key=os.path.getmtime)
            print(f"⚠️  인자 없음 - 최신 파일 자동 선택: {excel_path}")
            print(f"💡 사용법: python [3]GT_reivew_2.py [파일경로]\n")
        else:
            print("❌ data/ 폴더에 리뷰 파일이 없습니다.")
            print("사용법: python [3]GT_reivew_2.py data/your_review_file.xlsx")
            return
    
    # 파일 존재 확인
    if not os.path.exists(excel_path):
        print(f"❌ 파일을 찾을 수 없습니다: {excel_path}")
        return
    
    # 출력 경로 자동 생성
    output_path = None  # None이면 자동으로 _counts.xlsx 추가
    
    # .env 파일에서 API 키 읽기
    load_dotenv()
    api_key = os.getenv("CLAUDE_API_KEY")
    if not api_key:
        print("⚠️  CLAUDE_API_KEY를 .env 파일에서 찾을 수 없습니다.")
        print("💡 .env 파일을 생성하거나 환경변수를 설정하세요.")
        return
    
    # API 호출 간 대기 시간 (초) - Rate limit 방지
    delay = 1.0
    
    # 실행
    expand_keyword_classification(
        excel_path=excel_path,
        api_key=api_key,
        output_path=output_path,
        model=CLAUDE_MODEL,
        delay=delay
    )


if __name__ == "__main__":
    main()

