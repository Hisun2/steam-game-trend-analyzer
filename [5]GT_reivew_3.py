# -*- coding: utf-8 -*-
import pandas as pd
import json
import os
import time
import asyncio
from typing import List, Dict, Optional, Tuple
from anthropic import Anthropic, AsyncAnthropic
from dotenv import load_dotenv

# --------[초기 설정]----------- #
# 입력할 엑셀 파일 경로 (구분 칼럼이 추가될 파일)
# x = 'Best'
x = 'Worst'
EXCEL_PATH = f"C:/Users/EC21RNC/works/.venv/src/game_trend/steam_2025_10_classified_review_{x}_counts.xlsx"
# ----------------------------- #

async def classify_sentiment_with_claude_async(
    client: AsyncAnthropic,
    review_summary: str,
    index: int,
    total: int,
    model: str = "claude-haiku-4-5-20251001"
) -> Tuple[int, str]:
    """
    Claude API를 비동기로 호출하여 리뷰 요약의 긍정/부정을 판단합니다.
    
    Args:
        client: AsyncAnthropic 클라이언트 객체
        review_summary: 내용 요약 및 대표 리뷰 텍스트
        index: 현재 행 인덱스
        total: 전체 행 수
        model: 사용할 Claude 모델명
    
    Returns:
        (인덱스, 감정분류) 튜플: 'Best' (긍정) 또는 'Worst' (부정)
    """
    if not review_summary or review_summary.strip() == '':
        return (index, 'Worst')  # 기본값
    
    prompt = f"""다음은 게임 리뷰의 요약 및 대표 리뷰입니다:

{review_summary}

위 리뷰의 전반적인 감정을 판단해주세요.
- 긍정적인 내용이면 "Best"만 출력하세요
- 부정적인 내용이면 "Worst"만 출력하세요

답변은 반드시 "Best" 또는 "Worst" 중 하나만 출력해주세요. 다른 설명 없이 단어 하나만 출력하세요.

답변:"""
    
    try:
        message = await client.messages.create(
            model=model,
            max_tokens=50,
            messages=[
                {
                    "role": "user",
                    "content": prompt
                }
            ]
        )
        
        response_text = message.content[0].text.strip()
        
        # 응답에서 Best 또는 Worst 추출
        if "Best" in response_text or "best" in response_text or "긍정" in response_text:
            sentiment = "Best"
        elif "Worst" in response_text or "worst" in response_text or "부정" in response_text:
            sentiment = "Worst"
        else:
            # 명확하지 않은 경우 기본값
            print(f"    ⚠️ [{index + 1}/{total}] 불명확한 응답: {response_text} -> 기본값 'Worst' 적용")
            sentiment = "Worst"
        
        print(f"  ✓ [{index + 1}/{total}] 감정 분석 완료 → {sentiment}")
        return (index, sentiment)
    
    except Exception as e:
        print(f"  ❌ [{index + 1}/{total}] Claude API 호출 오류: {e}")
        return (index, "Worst")  # 오류 발생 시 기본값


async def classify_reviews_sentiment_async(
    excel_path: str,
    api_key: str,
    model: str,
    output_path: str = None,
    batch_size: int = 10,
    batch_delay: float = 2.0
) -> Optional[pd.DataFrame]:
    """
    Excel 파일의 '내용 요약 및 대표 리뷰 (발췌)' 칼럼을 읽고
    Claude API를 비동기로 사용하여 긍정/부정을 판단하여 '구분' 칼럼에 추가합니다.
    
    Args:
        excel_path: 입력 Excel 파일 경로
        api_key: Anthropic API 키
        model: 사용할 Claude 모델명
        output_path: 출력 Excel 파일 경로 (None이면 자동 생성)
        batch_size: 동시에 처리할 행 수 (기본 10개)
        batch_delay: 배치 간 대기 시간(초)
    
    Returns:
        처리된 DataFrame
    """
    print(f"\n{'='*80}")
    print(f"Excel 파일 읽기: {excel_path}")
    print(f"{'='*80}\n")
    
    # Excel 파일 읽기
    try:
        df = pd.read_excel(excel_path, engine='openpyxl')
        print(f"총 {len(df)}개 행 로드 완료")
        print(f"칼럼: {df.columns.tolist()}\n")
    except Exception as e:
        print(f"❌ Excel 파일 읽기 오류: {e}")
        return None
    
    # 필요한 칼럼 확인
    required_column = '내용 요약 및 대표 리뷰 (발췌)'
    if required_column not in df.columns:
        print(f"❌ 필요한 칼럼이 없습니다: '{required_column}'")
        print(f"현재 칼럼: {df.columns.tolist()}")
        return None
    
    # 출력 경로 설정
    if output_path is None:
        base_name = os.path.splitext(excel_path)[0]
        output_path = f"{base_name}_구분추가.xlsx"
    
    # Claude Async API 클라이언트 생성
    client = AsyncAnthropic(api_key=api_key)
    
    # '구분' 칼럼이 없으면 생성 (게임명 칼럼 바로 뒤에 배치)
    if '구분' not in df.columns:
        if '게임명' in df.columns:
            # 게임명의 인덱스를 찾아서 그 다음 위치에 구분 칼럼 삽입
            game_name_idx = df.columns.get_loc('게임명')
            df.insert(game_name_idx + 1, '구분', '')
        else:
            # 게임명 칼럼이 없으면 맨 앞에 추가
            df.insert(0, '구분', '')
    
    print(f"{'='*80}")
    print(f"리뷰 감정 분석 시작 (비동기 처리, {batch_size}개씩 배치)")
    print(f"{'='*80}\n")
    
    total_rows = len(df)
    
    # 배치별로 처리
    for batch_start in range(0, total_rows, batch_size):
        batch_end = min(batch_start + batch_size, total_rows)
        batch_indices = list(range(batch_start, batch_end))
        
        print(f"\n{'─'*80}")
        print(f"📦 배치 처리 중: [{batch_start + 1}~{batch_end}/{total_rows}]")
        print(f"{'─'*80}")
        
        # 배치 내 비동기 작업 생성
        tasks = []
        for idx in batch_indices:
            review_summary = str(df.at[idx, required_column] or '')
            
            # 빈 값 체크
            if not review_summary or review_summary.strip() == '':
                df.at[idx, '구분'] = 'Worst'
                print(f"  ○ [{idx + 1}/{total_rows}] 리뷰 내용 없음 → Worst")
            else:
                # 비동기 작업 추가
                task = classify_sentiment_with_claude_async(
                    client=client,
                    review_summary=review_summary,
                    index=idx,
                    total=total_rows,
                    model=model
                )
                tasks.append(task)
        
        # 배치 내 모든 작업을 병렬로 실행
        if tasks:
            results = await asyncio.gather(*tasks, return_exceptions=True)
            
            # 결과를 DataFrame에 반영
            for result in results:
                if isinstance(result, Exception):
                    print(f"  ❌ 처리 오류: {result}")
                else:
                    idx, sentiment = result
                    df.at[idx, '구분'] = sentiment
        
        # 배치 처리 완료 후 저장
        print(f"\n💾 중간 저장 중... ({batch_end}/{total_rows}개 처리 완료)")
        try:
            df.to_excel(output_path, index=False, engine='openpyxl')
            print(f"✅ 중간 저장 완료: {output_path}")
        except Exception as e:
            print(f"⚠️ 중간 저장 오류: {e}")
        
        # 다음 배치 전에 대기 (Rate limit 방지)
        if batch_end < total_rows and batch_delay > 0:
            print(f"⏱️  다음 배치 전 {batch_delay}초 대기...\n")
            await asyncio.sleep(batch_delay)
    
    # 최종 저장
    print(f"\n{'='*80}")
    print(f"최종 저장 중...")
    print(f"{'='*80}\n")
    
    try:
        df.to_excel(output_path, index=False, engine='openpyxl')
        print(f"✅ 저장 완료: {output_path}")
        print(f"   총 {len(df)}개 행 저장됨")
        
        # 통계 출력
        best_count = (df['구분'] == 'Best').sum()
        worst_count = (df['구분'] == 'Worst').sum()
        print(f"\n📊 분류 결과:")
        print(f"   - Best (긍정): {best_count}개")
        print(f"   - Worst (부정): {worst_count}개")
        
    except Exception as e:
        print(f"❌ 저장 오류: {e}")
    
    print(f"\n{'='*80}")
    print(f"전체 처리 완료")
    print(f"{'='*80}\n")
    
    return df


async def main_async():
    """
    메인 실행 함수 (비동기)
    """
    # 설정
    excel_path = EXCEL_PATH
    output_path = None  # None이면 자동으로 _구분추가.xlsx 추가
    CLAUDE_MODEL = "claude-haiku-4-5-20251001"
    
    # .env 파일에서 API 키 읽기
    load_dotenv(r"C:\Users\EC21RNC\works\.venv\.env")
    api_key = os.getenv("CLAUDE_API_KEY")
    if not api_key:
        print("⚠️  CLAUDE_API_KEY를 .env 파일에서 찾을 수 없습니다.")
        return
    
    # 동시에 처리할 개수 (배치 크기)
    batch_size = 10
    
    # 배치 간 대기 시간 (초) - Rate limit 방지
    batch_delay = 2.0
    
    # 실행
    start_time = time.time()
    
    await classify_reviews_sentiment_async(
        excel_path=excel_path,
        api_key=api_key,
        model=CLAUDE_MODEL,
        output_path=output_path,
        batch_size=batch_size,
        batch_delay=batch_delay
    )
    
    elapsed_time = time.time() - start_time
    print(f"\n⏱️  총 소요 시간: {elapsed_time:.2f}초 ({elapsed_time/60:.2f}분)")


def main():
    """
    메인 실행 함수 (동기 래퍼)
    """
    asyncio.run(main_async())


if __name__ == "__main__":
    main()

