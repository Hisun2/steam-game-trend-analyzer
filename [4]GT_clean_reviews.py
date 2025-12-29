# -*- coding: utf-8 -*-
"""
리뷰 데이터 정제 스크립트

긍정 리뷰 분석 결과에 잘못 분류된 부정 리뷰를 부정 파일로 이동하고,
game_id를 통일하여 최종 정제된 데이터 생성

사용법:
    python [3]GT_clean_reviews.py [긍정리뷰파일] [부정리뷰파일]
    
예시:
    python [3]GT_clean_reviews.py data/steam_nextfest_review_Best.xlsx data/steam_nextfest_review_Worst.xlsx
"""

import pandas as pd
import os
import sys
from datetime import datetime


def clean_review_data(best_file: str, worst_file: str, output_dir: str = "data"):
    """
    긍정/부정 리뷰 데이터를 정제합니다.
    
    Args:
        best_file: 긍정 리뷰 분석 결과 파일 경로
        worst_file: 부정 리뷰 분석 결과 파일 경로
        output_dir: 출력 디렉토리
    """
    print(f"\n{'='*80}")
    print("리뷰 데이터 정제 시작")
    print(f"{'='*80}\n")
    
    # 파일 존재 확인
    if not os.path.exists(best_file):
        print(f"❌ 파일을 찾을 수 없습니다: {best_file}")
        return
    if not os.path.exists(worst_file):
        print(f"❌ 파일을 찾을 수 없습니다: {worst_file}")
        return
    
    # 1. 데이터 로드
    print("📂 파일 로드 중...")
    try:
        df_pos = pd.read_excel(best_file)
        df_neg = pd.read_excel(worst_file)
        print(f"  ✅ 긍정 리뷰 로드: {len(df_pos)}개 레코드")
        print(f"  ✅ 부정 리뷰 로드: {len(df_neg)}개 레코드\n")
    except Exception as e:
        print(f"❌ 파일 로드 오류: {e}")
        return
    
    # 2. '구분' 컬럼 확인
    if '구분' not in df_pos.columns:
        print("⚠️  긍정 리뷰 파일에 '구분' 컬럼이 없습니다.")
        print("   → 이미 정제되었거나 구분 컬럼이 없는 구버전 파일일 수 있습니다.")
        print("   → 정제 없이 진행합니다.\n")
        
        # game_id가 없으면 생성
        if 'game_id' not in df_pos.columns:
            df_pos.insert(0, 'game_id', df_pos['게임명'].factorize()[0] + 1)
        if 'game_id' not in df_neg.columns:
            df_neg.insert(0, 'game_id', df_neg['게임명'].factorize()[0] + 1)
        
        # 바로 저장
        save_cleaned_data(df_pos, df_neg, best_file, worst_file, output_dir)
        return
    
    # 3. 잘못 분류된 레코드 추출
    print("🔍 잘못 분류된 레코드 확인 중...")
    worst_in_best = df_pos[df_pos['구분'] == 'Worst'].copy()
    best_in_worst = df_neg[df_neg['구분'] == 'Best'].copy() if '구분' in df_neg.columns else pd.DataFrame()
    
    print(f"  ⚠️  긍정 파일에서 Worst로 분류된 레코드: {len(worst_in_best)}개")
    if len(best_in_worst) > 0:
        print(f"  ⚠️  부정 파일에서 Best로 분류된 레코드: {len(best_in_worst)}개")
    print()
    
    if len(worst_in_best) == 0 and len(best_in_worst) == 0:
        print("✅ 잘못 분류된 레코드가 없습니다. 정제 불필요.\n")
        
        # game_id 통일만 수행
        if 'game_id' not in df_neg.columns:
            df_neg.insert(0, 'game_id', df_neg['게임명'].factorize()[0] + 1)
        
        game_name_to_id = dict(zip(df_neg['게임명'], df_neg['game_id']))
        
        if 'game_id' not in df_pos.columns:
            df_pos.insert(0, 'game_id', df_pos['게임명'].map(game_name_to_id))
        else:
            df_pos['game_id'] = df_pos['게임명'].map(game_name_to_id)
        
        save_cleaned_data(df_pos, df_neg, best_file, worst_file, output_dir)
        return
    
    # 4. game_id 통일 (부정 리뷰 파일 기준)
    print("🔗 game_id 통일 중...")
    
    # df_neg에 game_id가 없으면 생성
    if 'game_id' not in df_neg.columns:
        df_neg.insert(0, 'game_id', df_neg['게임명'].factorize()[0] + 1)
        print("  ✅ 부정 리뷰에 game_id 생성")
    
    # 게임명 → game_id 매핑 생성 (df_neg 기준)
    game_name_to_id = dict(zip(df_neg['게임명'], df_neg['game_id']))
    
    # df_pos에 game_id 할당
    if 'game_id' not in df_pos.columns:
        df_pos.insert(0, 'game_id', df_pos['게임명'].map(game_name_to_id))
    else:
        df_pos['game_id'] = df_pos['게임명'].map(game_name_to_id)
    
    # worst_in_best에 game_id 할당
    if 'game_id' not in worst_in_best.columns:
        worst_in_best.insert(0, 'game_id', worst_in_best['게임명'].map(game_name_to_id))
    else:
        worst_in_best['game_id'] = worst_in_best['게임명'].map(game_name_to_id)
    
    # best_in_worst에 game_id 할당 (있다면)
    if len(best_in_worst) > 0:
        if 'game_id' not in best_in_worst.columns:
            best_in_worst.insert(0, 'game_id', best_in_worst['게임명'].map(game_name_to_id))
        else:
            best_in_worst['game_id'] = best_in_worst['게임명'].map(game_name_to_id)
    
    print("  ✅ game_id 통일 완료\n")
    
    # 5. 레코드 이동
    print("📦 레코드 이동 중...")
    
    # df_pos에서 Best만 남김
    df_pos_clean = df_pos[df_pos['구분'] == 'Best'].copy()
    print(f"  ✅ 긍정 파일: {len(df_pos)} → {len(df_pos_clean)}개 (Best만)")
    
    # df_neg에서 Worst만 남김 (구분 컬럼이 있는 경우)
    if '구분' in df_neg.columns:
        df_neg_clean = df_neg[df_neg['구분'] == 'Worst'].copy()
    else:
        df_neg_clean = df_neg.copy()
    
    # worst_in_best를 df_neg에 추가
    if len(worst_in_best) > 0:
        df_neg_clean = pd.concat([df_neg_clean, worst_in_best], ignore_index=True)
        print(f"  ✅ 부정 파일: {len(df_neg)} → {len(df_neg_clean)}개 (Worst + 이동된 {len(worst_in_best)}개)")
    
    # best_in_worst를 df_pos에 추가 (있다면)
    if len(best_in_worst) > 0:
        df_pos_clean = pd.concat([df_pos_clean, best_in_worst], ignore_index=True)
        print(f"  ✅ 긍정 파일에 {len(best_in_worst)}개 추가")
    
    print()
    
    # 6. 결과 요약
    print(f"{'='*80}")
    print("정제 결과")
    print(f"{'='*80}")
    print(f"\n긍정 리뷰 (Best):")
    print(f"  총 {len(df_pos_clean)}개 레코드")
    if '구분' in df_pos_clean.columns:
        print(f"  구분별 카운트:")
        print(df_pos_clean['구분'].value_counts().to_string(header=False))
    
    print(f"\n부정 리뷰 (Worst):")
    print(f"  총 {len(df_neg_clean)}개 레코드")
    if '구분' in df_neg_clean.columns:
        print(f"  구분별 카운트:")
        print(df_neg_clean['구분'].value_counts().to_string(header=False))
    
    print()
    
    # 7. 저장
    save_cleaned_data(df_pos_clean, df_neg_clean, best_file, worst_file, output_dir)


def save_cleaned_data(df_pos, df_neg, best_file, worst_file, output_dir):
    """정제된 데이터를 하나의 파일로 통합하여 저장합니다."""
    print(f"{'='*80}")
    print("파일 저장 중")
    print(f"{'='*80}\n")
    
    # 출력 디렉토리 생성
    os.makedirs(output_dir, exist_ok=True)
    
    # '구분' 컬럼 추가
    if '구분' not in df_pos.columns:
        df_pos.insert(2, '구분', 'Best')  # game_id, 게임명 다음에 구분 추가
    if '구분' not in df_neg.columns:
        df_neg.insert(2, '구분', 'Worst')
    
    # 두 데이터프레임 통합
    df_combined = pd.concat([df_pos, df_neg], ignore_index=True)
    
    # game_id, 순위 기준으로 정렬
    if 'game_id' in df_combined.columns and '순위' in df_combined.columns:
        df_combined = df_combined.sort_values(['game_id', '순위'])
    elif 'game_id' in df_combined.columns:
        df_combined = df_combined.sort_values('game_id')
    
    # 입력 파일명에서 베이스명 추출
    base_name = os.path.basename(best_file).replace("_review_Best", "").replace("_counts", "").replace(".xlsx", "")
    
    # 출력 파일명 생성 (통합 파일)
    output_file = os.path.join(output_dir, f"{base_name}_리뷰분석_최종.xlsx")
    
    try:
        df_combined.to_excel(output_file, index=False)
        print(f"  ✅ 통합 파일 저장: {output_file}")
        print(f"     → 총 {len(df_combined)}개 레코드")
        print(f"     → Best (긍정): {len(df_pos)}개")
        print(f"     → Worst (부정): {len(df_neg)}개")
        
        print(f"\n{'='*80}")
        print("✅ 정제 완료!")
        print(f"{'='*80}\n")
        
    except Exception as e:
        print(f"❌ 저장 오류: {e}")


def main():
    """
    메인 실행 함수
    """
    import glob
    
    # 커맨드라인 인자로 파일 경로 받기
    if len(sys.argv) >= 3:
        best_file = sys.argv[1]
        worst_file = sys.argv[2]
        print(f"📁 긍정 리뷰 파일: {best_file}")
        print(f"📁 부정 리뷰 파일: {worst_file}")
    else:
        # 기본값: data 폴더에서 자동 검색
        print("⚠️  인자 없음 - data/ 폴더에서 자동 검색...\n")
        
        best_files = glob.glob("data/*_review_Best.xlsx") + glob.glob("data/*Best*.xlsx")
        worst_files = glob.glob("data/*_review_Worst.xlsx") + glob.glob("data/*Worst*.xlsx")
        
        if not best_files or not worst_files:
            print("❌ data/ 폴더에 리뷰 파일이 없습니다.")
            print("\n사용법:")
            print("  python [3]GT_clean_reviews.py [긍정리뷰파일] [부정리뷰파일]")
            print("\n예시:")
            print("  python [3]GT_clean_reviews.py data/steam_nextfest_review_Best.xlsx data/steam_nextfest_review_Worst.xlsx")
            return
        
        # 가장 최근 파일 선택
        best_file = max(best_files, key=os.path.getmtime)
        worst_file = max(worst_files, key=os.path.getmtime)
        
        print(f"📁 긍정 리뷰 파일 (자동 선택): {best_file}")
        print(f"📁 부정 리뷰 파일 (자동 선택): {worst_file}")
        print()
    
    # 정제 실행
    clean_review_data(best_file, worst_file)


if __name__ == "__main__":
    main()
