# -*- coding: utf-8 -*-
# 이 코드가 한글을 포함하고 있음을 알려주는 설정입니다.

# =====================================================================================
# 라이브러리 임포트 (필요한 도구들을 가져오는 부분)
# -------------------------------------------------------------------------------------
# 데이터 분석의 핵심 도구입니다. 엑셀 파일처럼 생긴 표(DataFrame)를 다룰 수 있게 해줍니다.
import pandas as pd
# 그래프를 그리고 시각화하는 데 사용되는 기본 도구입니다.
import matplotlib.pyplot as plt
# Matplotlib을 더 예쁘고 통계적으로 꾸며주는 시각화 도구입니다.
import seaborn as sns
# 엑셀 파일의 셀에 테두리, 글꼴, 정렬, 색상 등 서식을 적용할 때 사용합니다.
from openpyxl.styles import Border, Side, Font, Alignment, PatternFill
# 엑셀의 열 문자와 숫자(예: 'A' <-> 1)를 서로 변환할 때 사용합니다.
from openpyxl.utils import get_column_letter, column_index_from_string
# 엑셀 셀 좌표를 다룰 때 사용합니다. (현재 코드에서는 직접 사용되지 않음)
from openpyxl.utils.cell import coordinate_from_string
# 엑셀 파일을 읽거나 새로 쓸 때 사용하는 핵심 도구입니다.
from openpyxl import load_workbook, Workbook
# 엑셀 시트에 이미지를 삽입할 때 사용합니다.
from openpyxl.drawing.image import Image
# openpyxl로 데이터프레임을 쓰기 위한 유틸리티입니다.
from openpyxl.utils.dataframe import dataframe_to_rows
# 파일 경로를 다루거나 폴더를 만드는 등 운영체제와 관련된 기능을 사용합니다.
import os
# 객체를 복사할 때 사용합니다. (현재 코드에서는 직접 사용되지 않음)
from copy import copy
# 날짜와 시간을 다룰 때 사용합니다. (예: 오늘 날짜 가져오기)
from datetime import datetime
# 특정 패턴(예: *웹로그*.xlsx)과 일치하는 파일들을 찾을 때 사용합니다.
import glob
# 프로그램 실행 중 발생하는 경고 메시지를 제어할 때 사용합니다.
import warnings
# 정규 표현식(Regular Expression)을 사용하여 복잡한 문자열 패턴을 찾거나 바꿀 때 사용합니다.
import re
# GUI(그래픽 사용자 인터페이스) 창을 만들 때 사용하는 기본 도구입니다. (파일 선택 창)
import tkinter as tk
# tkinter를 이용해 파일 선택 대화상자나 메시지 박스를 띄울 때 사용합니다.
from tkinter import filedialog, messagebox
# 시스템 관련 기능을 다룰 때 사용합니다. (프로그램 종료 등)
import sys
# 파일을 복사하거나 이동할 때 사용합니다.
import shutil
from matplotlib.ticker import MaxNLocator, MultipleLocator
from openpyxl.worksheet.views import SheetView


# -------------------------------------------------------------------------------------
# 전역 설정 (코드 전체에 적용되는 기본 설정들)
# -------------------------------------------------------------------------------------
# 프로그램 실행 중 발생하는 자잘한 경고 메시지를 화면에 표시하지 않도록 설정합니다.
warnings.filterwarnings("ignore")

# --- 차트 위치 및 크기 설정 (픽셀 단위로 조정 가능) ---
DASHBOARD_CHART_CONFIG = {
    # '요약' 파이차트에 대한 설정
    'summary': {
        'position': 'B6',  # 차트가 시작될 엑셀 셀 위치 (B6 셀)
        'width': 350,      # 차트의 너비 (픽셀)
        'height': 280      # 차트의 높이 (픽셀)
    },
    # '브랜드별' 파이차트에 대한 설정
    'brand': {
        'position': 'G6',  # 차트가 시작될 엑셀 셀 위치 (G6 셀)
        'offset_x': 100,   # X축 미세조정 (현재 코드에서는 사용되지 않음)
        'offset_y': 100,   # Y축 미세조정 (현재 코드에서는 사용되지 않음)
        'width': 350,      # 너비
        'height': 280      # 높이
    },
    # '고객사별' 파이차트에 대한 설정
    'client': {
        'position': 'L6',  # 차트가 시작될 엑셀 셀 위치 (L6 셀)
        'width': 350,      # 너비
        'height': 280      # 높이
    }
}

# 히스토그램(데이터 분포를 보여주는 막대그래프)에 대한 설정
HISTOGRAM_CONFIG = {
    # 첫 번째 줄에 위치할 히스토그램들의 셀 위치
    'positions_row1': ['A18', 'E18', 'I18', 'M18'],
    # 두 번째 줄에 위치할 히스토그램들의 셀 위치
    'positions_row2': ['C29', 'G29', 'K29'],
    'width': 300,  # 히스토그램 너비 (픽셀)
    'height': 240  # 히스토그램 높이 (픽셀)
}

# 브랜드 고정 순서 설정
BRAND_ORDER = ['BMW', 'BENZ', 'VW', 'AUDI', 'TOYOTA', 'JAGLR', 'HONDA']


# --- 그래프 전역 스타일 설정 ---
# seaborn 라이브러리를 사용해 그래프 배경에 눈금(ticks)을 표시하도록 기본 스타일을 설정합니다.
sns.set_style("ticks")
# 그래프에 사용될 기본 한글 폰트를 '맑은 고딕'으로 설정합니다. (그래프에서 한글이 깨지지 않게 함)
plt.rcParams['font.family'] = 'Malgun Gothic'
# 그래프에서 마이너스(-) 부호가 깨지지 않도록 설정합니다.
plt.rcParams['axes.unicode_minus'] = False


# =====================================================================================
# 함수 정의 (특정 작업을 수행하는 코드 묶음)
# =====================================================================================

# -------------------------------------------------------------------------------------
# 파일 처리 관련 함수들
# -------------------------------------------------------------------------------------
def select_excel_file():
    """파일 선택 대화상자를 열어 사용자가 분석할 엑셀 파일을 직접 고르게 하는 함수"""
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    print("분석할 엑셀 파일을 선택해주세요.")
    file_path = filedialog.askopenfilename(
        title="웹로그 데이터 파일 선택",
        filetypes=[
            ("Excel files", "*.xlsx *.xls"),
            ("Excel 2007-365", "*.xlsx"),
            ("Excel 97-2003", "*.xls"),
            ("All files", "*.*")
        ],
        initialdir=os.getcwd()
    )
    root.destroy()
    if not file_path:
        print("파일이 선택되지 않았습니다. 프로그램을 종료합니다.")
        return None
    if not os.path.exists(file_path):
        print(f"선택한 파일이 존재하지 않습니다: {file_path}")
        return None
    if not (file_path.lower().endswith('.xlsx') or file_path.lower().endswith('.xls')):
        print("엑셀 파일(.xlsx 또는 .xls)만 지원됩니다.")
        return None
    print(f"선택된 파일: {file_path}")
    return file_path

def ensure_minimum_one_visible_sheet(wb):
    """엑셀 파일(워크북)에 최소 한 개의 보이는 시트가 있도록 보장하는 함수"""
    if len(wb.sheetnames) == 0:
        wb.create_sheet('임시')
    if 'Sheet' in wb.sheetnames and len(wb.sheetnames) > 1:
        wb.remove(wb['Sheet'])

def convert_xls_to_xlsx(xls_path):
    """구형 .xls 엑셀 파일을 신형 .xlsx 파일로 변환하는 함수"""
    xlsx_path = os.path.splitext(xls_path)[0] + ".xlsx"
    try:
        with pd.ExcelFile(xls_path) as excel:
            with pd.ExcelWriter(xlsx_path, engine='openpyxl') as writer:
                for sheet_name in excel.sheet_names:
                    df = excel.parse(sheet_name)
                    df.to_excel(writer, sheet_name=sheet_name, index=False)

        # .xls 파일은 변환 후 삭제
        try:
            os.remove(xls_path)
            print(f"[INFO] .xls 파일 삭제 완료: {xls_path}")
        except Exception as e:
            print(f"[ERROR] .xls 파일 삭제 실패: {e}")
    except Exception as e:
        print(f"[ERROR] 파일 변환 중 오류 발생: {e}")
        return xls_path
    return xlsx_path


def copy_file_to_current_dir(file_path):
    """다른 폴더에 있는 파일을 현재 스크립트가 실행되는 폴더로 복사하고 원본은 삭제하는 함수"""
    current_dir = os.getcwd()
    file_name = os.path.basename(file_path)
    local_file_path = os.path.join(current_dir, file_name)
    # 파일이 이미 현재 디렉토리에 있는지 확인
    if os.path.abspath(file_path) == os.path.abspath(local_file_path):

        return file_path
    try:
        shutil.copy2(file_path, local_file_path)

        try:
            os.remove(file_path)
            print(f"[INFO] 원본 파일 삭제 완료: {file_path}")
        except Exception as e:
            print(f"[ERROR] 원본 파일 삭제 실패: {e}")
        return local_file_path
    except Exception as e:
        print(f"[ERROR] 파일 복사 중 오류 발생: {e}")
        return file_path # 복사 실패 시 원본 경로 반환

def read_all_sheets(file_path):
    """엑셀 파일의 모든 시트 데이터를 읽어서 하나의 데이터 프레임으로 합치는 함수"""
    try:
        engine = 'xlrd' if file_path.endswith('.xls') else 'openpyxl'
        xls = pd.ExcelFile(file_path, engine=engine)
        df_list = []
        for sheet in xls.sheet_names:
            try:
                df = pd.read_excel(file_path, sheet_name=sheet)
                df['출처시트'] = sheet
                df_list.append(df)
            except Exception as e:
                print(f"시트 '{sheet}' 읽기 오류: {e}")
        if not df_list:
            raise ValueError("모든 시트가 비어있습니다.")
        return pd.concat(df_list, ignore_index=True)
    except Exception as e:
        print(f"모든 시트 읽기 오류: {e}")
        raise

# -------------------------------------------------------------------------------------
# 데이터 처리 및 분석 관련 함수들
# -------------------------------------------------------------------------------------
def process_data_and_remove_duplicates(df):
    """'주문확정 200' 행은 모두 유지하고 나머지 데이터의 중복만 제거하는 함수"""
    original_count = len(df)
    print(f"[중복제거] 시작 - 원본 데이터: {original_count:,}건")

    date_columns = [col for col in df.columns if any(keyword in col.lower() for keyword in ['날짜', 'date', '조회', '일자', '시간'])]
    inquiry_date_col = next((col for col in date_columns if '조회' in col), date_columns[0] if date_columns else None)

    if inquiry_date_col is None:
        print("[중복제거] 날짜 컬럼을 찾을 수 없어 중복제거를 건너뜁니다.")
        return df.copy(), original_count, 0, inquiry_date_col, create_duplicate_detail_summary(df, original_count, 0, "날짜 컬럼 없음")

    def extract_date_prefix(date_value):
        if pd.isna(date_value): return None
        if isinstance(date_value, pd.Timestamp): return date_value.strftime('%Y%m%d')
        date_str = str(date_value)
        date_digits = ''.join(filter(str.isdigit, date_str))
        return date_digits[:8] if len(date_digits) >= 8 else date_digits

    df['날짜_8자리'] = df[inquiry_date_col].apply(extract_date_prefix)

    required_cols = ['거래처명', '품번']
    if any(col not in df.columns for col in required_cols):
        print(f"[중복제거] 필수 컬럼 누락 - 중복제거를 건너뜁니다.")
        return df.drop(columns=['날짜_8자리']), original_count, 0, inquiry_date_col, create_duplicate_detail_summary(df, original_count, 0, "필수 컬럼 누락")

    if '주문확정' not in df.columns:
        print("[중복제거] '주문확정' 컬럼 없음 - 기존 방식으로 중복제거")
        df_final = df.drop_duplicates(subset=['거래처명', '품번', '날짜_8자리'], keep='first')
        removed_count = original_count - len(df_final)
        duplicate_detail = create_duplicate_detail_summary(df, original_count, removed_count, inquiry_date_col)
        return df_final.drop(columns=['날짜_8자리']), original_count, removed_count, inquiry_date_col, duplicate_detail

    # --- 새로운 중복 제거 로직 ---
    # 1. '주문확정 200'과 '기타' 데이터로 분리
    confirmed_df = df[df['주문확정'] == 200].copy()
    other_df = df[df['주문확정'] != 200].copy()

    print(f"[중복제거] 주문확정(200) 건: {len(confirmed_df):,}건 (모두 유지)")
    print(f"[중복제거] 기타 데이터: {len(other_df):,}건 (중복제거 대상)")

    other_before_count = len(other_df)
    
    # 2. '주문확정'된 이력이 있는 로그를 '기타' 데이터에서 제거
    if not confirmed_df.empty:
        confirmed_keys = confirmed_df[['거래처명', '품번', '날짜_8자리']].drop_duplicates()
        # indicator를 이용해 '기타'에만 존재하는 행을 찾음 (anti-join)
        merged = pd.merge(other_df, confirmed_keys, on=['거래처명', '품번', '날짜_8자리'], how='left', indicator=True)
        other_df = merged[merged['_merge'] == 'left_only'].drop(columns=['_merge'])

    # 3. 남은 '기타' 데이터 내에서 자체적인 중복 제거
    other_df_final = other_df.drop_duplicates(subset=['거래처명', '품번', '날짜_8자리'], keep='first')

    # 4. 보존된 '주문확정' 데이터와 정리된 '기타' 데이터를 합침
    df_final = pd.concat([confirmed_df, other_df_final], ignore_index=True)
    
    # 최종 결과 계산
    total_removed_count = original_count - len(df_final)
    duplicate_detail = create_duplicate_detail_summary(df, original_count, total_removed_count, inquiry_date_col, new_logic=True)

    print(f"[중복제거] 완료 - 최종 데이터: {len(df_final):,}건, 제거: {total_removed_count:,}건")

    return df_final.drop(columns=['날짜_8자리']), original_count, total_removed_count, inquiry_date_col, duplicate_detail

def create_duplicate_detail_summary(df, original_count, removed_count, note="", new_logic=False):
    """중복제거 상세 요약 보고서를 만드는 함수"""
    final_count = original_count - removed_count
    removal_rate = (removed_count / original_count * 100) if original_count > 0 else 0
    
    if new_logic:
        # 새로운 로직에 대한 설명
        detail_data = [
            {"항목": "원본 데이터 건수", "값": f"{original_count:,}건", "비고": "중복제거 전 전체 데이터"},
            {"항목": "중복제거 후 건수", "값": f"{final_count:,}건", "비고": "최종 분석 대상 데이터"},
            {"항목": "제거된 중복 건수", "값": f"{removed_count:,}건", "비고": f"중복제거율: {removal_rate:.1f}%"},
            {"항목": "중복제거 기준", "값": "거래처명 + 품번 + 날짜", "비고": f"날짜 기준: {note}"},
            {"항목": "중복 처리 방식", "값": "'주문확정(200)' 행은 모두 유지", "비고": "'기타' 데이터 내에서만 중복을 제거합니다."}
        ]
    else:
        # 기존 로직에 대한 설명
        detail_data = [
            {"항목": "원본 데이터 건수", "값": f"{original_count:,}건", "비고": "중복제거 전 전체 데이터"},
            {"항목": "중복제거 후 건수", "값": f"{final_count:,}건", "비고": "최종 분석 대상 데이터"},
            {"항목": "제거된 중복 건수", "값": f"{removed_count:,}건", "비고": f"중복제거율: {removal_rate:.1f}%"},
            {"항목": "중복제거 기준", "값": "거래처명 + 품번 + 날짜", "비고": note if note else "날짜는 앞 8자리 기준"},
            {"항목": "중복 처리 방식", "값": "주문확정(200) 우선 유지", "비고": "동일 조건에 주문확정 건이 있으면 해당 건만 유지합니다."}
        ]
    return pd.DataFrame(detail_data)

# ==================================================================
# 브랜드 처리 규칙 변경 및 데이터 정제 강화
def prepare_datasets(df):
    """분석을 위해 데이터를 세 종류로 나누고 정제하는 함수"""
    if '그룹명' in df.columns:
        # 규칙 1: '재고X 요약' 전용 브랜드명 생성 (7개 외 브랜드명 유지)
        def standardize_brands_for_nostock(name):
            if pd.isna(name) or str(name).strip() == '':
                return 'etc.'
            
            name_str = str(name)
            name_upper = name_str.upper()
            clean_name = re.sub(r'[^A-Z0-9]', '', name_upper)
            
            if 'AUDI' in clean_name: return 'AUDI'
            if 'BMW' in clean_name or 'MINI' in clean_name: return 'BMW'
            if 'BENZ' in clean_name: return 'BENZ'
            if 'HONDA' in clean_name: return 'HONDA'
            if 'JAGUAR' in clean_name or 'LANDROVER' in clean_name: return 'JAGLR'
            if 'TOYOTA' in clean_name or 'LEXUS' in clean_name or 'LT' in clean_name: return 'TOYOTA'
            if 'VW' in clean_name or 'VOLKSWAGEN' in clean_name: return 'VW'
            
            return name_str # 일치하지 않으면 원본 이름 반환

        # 규칙 2: 나머지 모든 시트용 브랜드명 생성 (7개 외 'etc.'로 통합)
        def standardize_brands_fully(name):
            if pd.isna(name) or str(name).strip() == '':
                return 'etc.'

            name_upper = str(name).upper()
            clean_name = re.sub(r'[^A-Z0-9]', '', name_upper)

            if 'AUDI' in clean_name: return 'AUDI'
            if 'BMW' in clean_name or 'MINI' in clean_name: return 'BMW'
            if 'BENZ' in clean_name: return 'BENZ'
            if 'HONDA' in clean_name: return 'HONDA'
            if 'JAGUAR' in clean_name or 'LANDROVER' in clean_name: return 'JAGLR'
            if 'TOYOTA' in clean_name or 'LEXUS' in clean_name or 'LT' in clean_name: return 'TOYOTA'
            if 'VW' in clean_name or 'VOLKSWAGEN' in clean_name: return 'VW'
            
            return 'etc.' # 일치하지 않으면 'etc.'로 통합

        df['그룹명_재고X'] = df['그룹명'].apply(standardize_brands_for_nostock)
        df['그룹명'] = df['그룹명'].apply(standardize_brands_fully)

    # 주문확정 여부로 데이터 분리
    if '주문확정' not in df.columns:
        df_confirmed = df.copy()
        df_unconfirmed = pd.DataFrame()
    else:
        df_confirmed = df[df["주문확정"] == 200]
        df_unconfirmed = df[df["주문확정"] != 200]

    # 유효한 주문수만 필터링
    if '주문수' in df_confirmed.columns and len(df_confirmed) > 0:
        def is_empty_order_qty(value):
            if pd.isna(value) or value == "" or str(value).strip() == "": return True
            if str(value).lower() in ['nan', 'none', 'null']: return True
            if isinstance(value, (int, float)) and value == 0: return True
            return False
        df_confirmed = df_confirmed[~df_confirmed["주문수"].apply(is_empty_order_qty)]

    # 재고 유무로 데이터 분리
    if '가용재고' in df.columns and len(df_unconfirmed) > 0:
        df_unconfirmed_nostock = df_unconfirmed[df_unconfirmed["가용재고"].fillna(0) == 0]
        df_unconfirmed_stock = df_unconfirmed[df_unconfirmed["가용재고"].fillna(0) > 0]
    else:
        df_unconfirmed_nostock = pd.DataFrame()
        df_unconfirmed_stock = df_unconfirmed.copy() if len(df_unconfirmed) > 0 else pd.DataFrame()

    # 데이터 일관성을 위해 '품번'이 없는 행은 최종적으로 제거
    if '품번' in df.columns:
        df_confirmed.dropna(subset=['품번'], inplace=True)
        df_unconfirmed_stock.dropna(subset=['품번'], inplace=True)
        df_unconfirmed_nostock.dropna(subset=['품번'], inplace=True)

    return df_confirmed, df_unconfirmed_stock, df_unconfirmed_nostock

# ==================================================================
# [수정] create_unsold_summary 함수
# ==================================================================
def create_unsold_summary(df_unconfirmed_stock):
    """미판매 데이터(재고 있음)에 대한 브랜드별 요약 정보를 만드는 함수 (BRAND_ORDER 정렬 적용)"""
    if '그룹명' not in df_unconfirmed_stock.columns or '금액' not in df_unconfirmed_stock.columns or len(df_unconfirmed_stock) == 0:
        return pd.DataFrame()
    
    total_unsold_amount = df_unconfirmed_stock['금액'].sum()
    
    agg_dict = {"금액": ["sum", "count"]}
    if '할인율' in df_unconfirmed_stock.columns:
        agg_dict["할인율"] = "mean"
        
    grouped = df_unconfirmed_stock.groupby("그룹명").agg(agg_dict)
    
    # 컬럼 이름 재설정
    new_cols = ['총금액', '총건수']
    if '할인율' in df_unconfirmed_stock.columns:
        new_cols.append('평균할인율')
    grouped.columns = new_cols

    # BRAND_ORDER에 맞춰 정렬
    all_brands_in_data = grouped.index.tolist()
    other_brands = [b for b in all_brands_in_data if b not in BRAND_ORDER and b != 'etc.']
    etc_brand = ['etc.'] if 'etc.' in all_brands_in_data else []
    final_brand_order = BRAND_ORDER + sorted(other_brands) + etc_brand
    
    # reindex를 사용하여 정렬하고, 누락된 브랜드는 0으로 채움
    grouped = grouped.reindex(final_brand_order, fill_value=0).reset_index().rename(columns={'index': '그룹명'})
    
    # 나머지 계산
    grouped['금액비율(%)'] = grouped['총금액'].apply(lambda x: round(100 * x / total_unsold_amount, 1) if total_unsold_amount > 0 else 0)
    
    if '평균할인율' in grouped.columns:
        grouped['평균할인율'] = grouped['평균할인율'].round(1)
    else:
        grouped['평균할인율'] = 0
        
    grouped['총금액_표시'] = grouped['총금액'].apply(lambda x: f"{x:,.0f}")
    grouped['총건수_표시'] = grouped['총건수'].apply(lambda x: f"{x:,}")
    
    result = grouped[['그룹명', '총건수_표시', '총금액_표시', '금액비율(%)', '평균할인율']].copy()
    result.columns = ['그룹명', '미판매건수', '미판매금액', '금액비율(%)', '평균할인율']
    
    # 건수가 0인 행은 최종 결과에서 제외
    result = result[result['미판매건수'] != '0']
    
    return result

# -------------------------------------------------------------------------------------
# 차트 생성 관련 함수들
# -------------------------------------------------------------------------------------
def create_chart(data, labels, title, filename, chart_type='pie', size=(7.5, 6), label_fontsize=14):
    """데이터를 받아 파이 차트 또는 다른 유형의 차트를 이미지 파일로 생성하는 함수"""
    from collections import defaultdict
    plt.figure(figsize=size)

    def clean_label(label):
        if len(str(label)) > 8 and label != "etc.":
            if "미판매" in label:
                if "조회 O" in label and "가용재고 O" in label: return "미판매(재고O)"
                elif "재고 X" in label: return "재고X"
                else: return "미판매"
            elif "수주" in label or "판매" in label: return "판매"
            else: return label[:8] + "..."
        return label

    cleaned_labels = [clean_label(label) for label in labels]
    label_sum = defaultdict(float)
    for value, label in zip(data, cleaned_labels):
        label_sum[label] += value
    data = list(label_sum.values())
    labels = list(label_sum.keys())

    if chart_type == 'pie':
        threshold = 4.0
        large_items, large_labels, small_sum = [], [], 0
        total_data = sum(data)
        for value, label in zip(data, labels):
            percentage = 100 * value / total_data if total_data > 0 else 0
            if percentage >= threshold:
                large_items.append(value)
                large_labels.append(label)
            else:
                small_sum += value
        if small_sum > 0:
            large_items.append(small_sum)
            large_labels.append("etc.")
        
        def autopct_func(pct):
            total = sum(large_items)
            for item, label in zip(large_items, large_labels):
                item_pct = 100 * item / total if total > 0 else 0
                if abs(item_pct - pct) < 0.1:
                    return f'{label}\n{pct:.0f}%'
            return f'{pct:.0f}%'
        
        plt.pie(large_items, autopct=autopct_func, colors=plt.cm.Paired(range(len(large_items))), startangle=90, textprops={'fontsize': label_fontsize, 'fontweight': 'bold'})
        plt.axis('equal')
        plt.subplots_adjust(left=0.1, right=0.9, top=0.85, bottom=0.15)
    
    plt.title(title, fontsize=15, fontweight='bold', pad=15)
    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches='tight', transparent=True)
    plt.close()
    return filename

def create_histogram(data, title, filename, brand_name, size=(6, 3.75)):
    plt.figure(figsize=size)

    # 기본값
    bin_count = 20
    x_limits = (0, 50)
    y_limits = (0, 30)
    y_tick_interval = None

    # 브랜드별 조건
    brand_settings = {
        'BMW':   {'x': (10, 30), 'y': (5, 180)},
        'BENZ':  {'x': (20, 40), 'y': (5, 180)},
        'AUDI':  {'x': (10, 40), 'y': (5, 40)},
        'VW':    {'x': (10, 50), 'y': (0, 40)},
        'JAGLR': {'x': (0, 30),  'y': (0, 20), 'bins': 10, 'ytick': 5},
        'HONDA': {'x': (0, 30),  'y': (0, 20), 'bins': 10, 'ytick': 5}
    }

    if brand_name in brand_settings:
        settings = brand_settings[brand_name]
        x_limits = settings.get('x', x_limits)
        y_limits = settings.get('y', y_limits)
        bin_count = settings.get('bins', bin_count)
        y_tick_interval = settings.get('ytick', None)

    sns.histplot(data, bins=bin_count, kde=True, color="#1F77B4")
    plt.title(f"{brand_name}", fontsize=12, fontweight='bold')
    plt.xlabel("할인율 (%)", fontsize=10)
    plt.ylabel("건수", fontsize=10)
    plt.xlim(x_limits)
    plt.ylim(y_limits)

    if y_tick_interval:
        from matplotlib.ticker import MultipleLocator
        plt.gca().yaxis.set_major_locator(MultipleLocator(y_tick_interval))

    plt.grid(True, alpha=0.3)
    plt.tight_layout()
    plt.savefig(filename, dpi=300, bbox_inches='tight', transparent=True)
    plt.close()
    return filename


# -------------------------------------------------------------------------------------
# 엑셀 파일 조작 관련 함수들
# -------------------------------------------------------------------------------------
def insert_image_to_excel(ws, image_path, position, width=450, height=360):
    """엑셀 시트의 특정 위치에 이미지를 삽입하는 함수"""
    try:
        img = Image(image_path)
        img.width = width
        img.height = height
        ws.add_image(img, position)
        return True
    except Exception as e:
        print(f"이미지 삽입 실패: {e}")
        return False

def apply_excel_formatting(wb, sheet_columns_map):
    """엑셀 파일 전체에 걸쳐 셀 테두리, 숫자 서식 등 공통 서식을 적용하는 함수"""
    border_style = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    for sheet_name in wb.sheetnames:
        if sheet_name == "대시보드": continue
        ws = wb[sheet_name]
        
        if sheet_name == "히스토그램":
            for row in range(1, ws.max_row + 1):
                for col in range(9, 16):
                    cell = ws.cell(row=row, column=col)
                    if cell.value is not None and str(cell.value).strip():
                        cell.border = border_style
        elif sheet_name == "재고X 요약":
            for row in range(1, ws.max_row + 1):
                for col in range(1, 4):
                    cell = ws.cell(row=row, column=col)
                    if cell.value is not None and str(cell.value).strip():
                        cell.border = border_style
            for row in range(1, ws.max_row + 1):
                for col in range(5, 7):
                    cell = ws.cell(row=row, column=col)
                    if cell.value is not None and str(cell.value).strip():
                        cell.border = border_style
        else:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None and str(cell.value).strip():
                        cell.border = border_style

        for col in ws.columns:
            max_length = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = max_length + 8
            
        if sheet_name in sheet_columns_map:
            for col_letter in sheet_columns_map[sheet_name]:
                if (sheet_name == "할인율 상세" or sheet_name == "미판매 상세") and col_letter == "B": continue
                col_idx = column_index_from_string(col_letter)
                for row in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row, column=col_idx)
                    try:
                        if isinstance(cell.value, str):
                            val = int(round(float(cell.value.replace(",", "")), 0))
                            cell.value = val
                        elif isinstance(cell.value, (int, float)):
                            cell.value = int(round(cell.value, 0))
                        cell.number_format = '#,##0'
                    except (ValueError, TypeError):
                        pass

# =====================================================================================
# 메인 실행 로직 (프로그램의 실제 동작이 이루어지는 부분)
# =====================================================================================
def main():
    """프로그램의 전체 흐름을 제어하는 메인 함수"""
    print("=== 웹로그 분석 시작 ===")
    
    # 이 변수에 처리할 파일의 현재 경로를 저장합니다.
    processed_file_path = select_excel_file()
    if processed_file_path is None:
        return

    if processed_file_path.lower().endswith('.xls'):
        print("Excel 97-2003 형식 파일을 Excel 2007+ 형식으로 변환 중...")
        processed_file_path = convert_xls_to_xlsx(processed_file_path)

    # 파일을 스크립트 위치로 복사하고, 원본은 삭제합니다.
    # 이제부터는 복사된 로컬 파일을 사용합니다.
    processed_file_path = copy_file_to_current_dir(processed_file_path)

    try:
        df = read_all_sheets(processed_file_path)
    except Exception as e:
        print(f"파일을 읽는 중 오류가 발생했습니다: {e}")
        return

    
    company_map = {
        '디에스(DS)오토파츠': '(주)대신오토파츠', '비히클랩(주)': '제뉴인카앤파츠(주)', '바른오토파츠': '(주)오케이파츠',
        '코스믹스테이트(주) (COSMIC STATE)': '(주)제이피파츠', '(주)인터카스 코리아': '(주)인터카스코리아',
        '(주)인터카스코리아': '(주)인터카스코리아', '(주)에이치에스모터스': '(주)에이치에스모터스', '에이치에스오토파츠(주)': '(주)에이치에스모터스',
        '(주)대신오토파츠': '(주)대신오토파츠', '(주)대신오토파츠.대구': '(주)대신오토파츠', '제뉴인카앤파츠(주)': '제뉴인카앤파츠(주)',
        '(주)마이게러지': '제뉴인카앤파츠(주)', '(주)스피드메이트수원센터': '(주)스피드메이트수원센터', '에스엠(SM)오토파츠': '(주)스피드메이트수원센터',
        '(주)오케이파츠': '(주)오케이파츠', '(주)제이피파츠': '(주)제이피파츠', 'MJ파츠': '(MJ)파츠', '(MJ)파츠': '(MJ)파츠', '전우APS': '(주)전우에이피에스(APS)승용'
    }
    if '거래처명' in df.columns:
        df['거래처명'] = df['거래처명'].replace(company_map)
    else:
        print("[WARNING] '거래처명' 컬럼을 찾을 수 없어 통합을 건너뜁니다.")

    df, original_count, total_removed_count, inquiry_date_col, duplicate_detail = process_data_and_remove_duplicates(df)
    
    df_confirmed, df_unconfirmed_stock, df_unconfirmed_nostock = prepare_datasets(df)

    # 파일명 생성 로직
    filename_part = ""
    title_date_part = ""
    if inquiry_date_col in df.columns:
        valid_dates = pd.to_datetime(df[inquiry_date_col].astype(str).str.replace(r'\D', '', regex=True).str[:8], format='%Y%m%d', errors='coerce').dropna()
        if not valid_dates.empty:
            min_date, max_date = valid_dates.min(), valid_dates.max()
            if min_date == max_date:
                filename_part = f"{min_date.strftime('%y%m%d')}"
                title_date_part = f"({min_date.strftime('%y.%m.%d')})"
            else:
                filename_part = f"{min_date.strftime('%y%m%d')}~{max_date.strftime('%d')}"
                title_date_part = f"({min_date.strftime('%y.%m.%d')}~{max_date.strftime('%d')})"
    
    if not filename_part: # 날짜를 찾지 못한 경우 오늘 날짜 사용
        filename_part = datetime.now().strftime("%y%m%d")

    
    # 출력 폴더 설정 (년/월별 폴더 생성 로직 추가)
    # 파일 이름 앞 6자리(예: 250806)에서 년(25)과 월(08)을 추출합니다.
    year_str = filename_part[:2]
    month_str = filename_part[2:4]
    
    # '25년08월' 과 같은 형식의 폴더 이름을 만듭니다.
    year_month_folder = f"{year_str}년{month_str}월"
    
    # 최종 저장 위치: 공유폴더
    network_base_dir = r"\\Desktop-qhg1qp1\PMDT\30. 웹로그 분석데이터"
    output_dir = os.path.join(network_base_dir, year_month_folder)
    os.makedirs(output_dir, exist_ok=True)
    
    # 최종 파일 저장 경로를 설정합니다.
    output_path = os.path.join(output_dir, f"{filename_part}_웹로그분석_요약.xlsx")

    for folder in ["histograms/", "charts/"]:
        os.makedirs(folder, exist_ok=True)
    if os.path.exists(output_path):
        os.remove(output_path)

    wb = Workbook()
    ensure_minimum_one_visible_sheet(wb)
    required_sheets = ["대시보드", "구분 요약", "판매 요약", "미판매 요약", "재고X 요약", "주요 거래처 TOP20", "히스토그램", "할인율 상세", "미판매 상세", "중복제거 상세", "데이터 정제 과정"]
    for sheet_name in required_sheets:
        if sheet_name not in wb.sheetnames:
            wb.create_sheet(sheet_name)
    if "대시보드" in wb.sheetnames:
        wb.move_sheet("대시보드", offset=-len(wb.sheetnames))
    ensure_minimum_one_visible_sheet(wb)
    wb.save(output_path)
    
    data_cleaning_summary = pd.DataFrame([
        {"단계": "1. 데이터 표준화", "내용": "거래처명(통합) 및 브랜드명(규칙에 따라 표준화/원본유지) 처리", "세부사항": "'재고X 요약'은 특별 규칙 적용, 그 외에는 7개 브랜드 외 'etc.'로 통합. '그룹명' 빈칸은 'etc.'로 처리"},
        {"단계": "2. 중복 데이터 제거", "내용": "동일 거래처가 동일한 날짜에 동일 품번을 조회한 중복 로그 제거", "세부사항": "'거래처명+품번+날짜' 기준, 주문확정(200) 건을 우선 유지하고, 없으면 첫 로그를 유지"},
        {"단계": "3. 데이터 분류", "내용": "정제된 데이터를 '판매', '미판매(재고O)', '재고X' 세 그룹으로 분류", "세부사항": "'주문확정' 및 '가용재고' 열의 값을 기준으로 분류"},
        {"단계": "4. 유효 데이터 필터링", "내용": "분석 정확도를 위해 유효하지 않은 데이터 제거", "세부사항": "'판매' 그룹에서 '주문수'가 없거나 0인 데이터 제거. 모든 분석에서 '품번'이 없는 데이터 제거."},
    ])
    
    # --- 데이터 분석 및 테이블 생성 ---
    def percent(part, whole):
        return round(100 * part / whole, 1) if whole else 0
    total_count = len(df_confirmed) + len(df_unconfirmed_stock) + len(df_unconfirmed_nostock)
    total_amount = df['금액'].sum() if '금액' in df.columns else 0
    
    # '구분 요약' 데이터
    summary_data = []
    confirmed_amount = df_confirmed['금액'].sum() if '금액' in df_confirmed.columns else 0
    summary_data.append({"구분": "판매", "건수": f"{len(df_confirmed):,}", "건수비율(%)": percent(len(df_confirmed), total_count), "총금액": f"{confirmed_amount:,}", "금액비율(%)": percent(confirmed_amount, total_amount)})
    for df_group, label in [(df_unconfirmed_stock, "미판매(재고O)"), (df_unconfirmed_nostock, "재고X")]:
        amount = df_group['금액'].sum() if '금액' in df_group.columns else 0
        summary_data.append({"구분": label, "건수": f"{len(df_group):,}", "건수비율(%)": percent(len(df_group), total_count), "총금액": f"{amount:,}", "금액비율(%)": percent(amount, total_amount)})
    summary_df = pd.DataFrame(summary_data)

    # '판매 요약' 데이터
    grouped = pd.DataFrame()
    if '그룹명' in df_confirmed.columns:
        if not df_confirmed.empty and '금액' in df_confirmed.columns:
            agg_dict = {"금액": "sum", "주문확정": "count"}
            if '할인율' in df_confirmed.columns: agg_dict['할인율'] = 'mean'
            
            grouped = df_confirmed.groupby("그룹명").agg(agg_dict).rename(columns={"주문확정": "판매건수", "금액": "판매금액", "할인율": "평균할인율"})
            
            # 브랜드 순서 고정 로직
            all_brands_in_data = grouped.index.tolist()
            other_brands = [b for b in all_brands_in_data if b not in BRAND_ORDER and b != 'etc.']
            final_brand_order = BRAND_ORDER + sorted(other_brands) + (['etc.'] if 'etc.' in all_brands_in_data else [])

            grouped = grouped.reindex(final_brand_order, fill_value=0).reset_index().rename(columns={'index': '그룹명'})
            
            total_sales_amount = grouped["판매금액"].sum()
            grouped["금액비율(%)"] = grouped["판매금액"].apply(lambda x: int(round(100 * x / total_sales_amount)) if total_sales_amount > 0 else 0)
            
            grouped["판매금액"] = grouped["판매금액"].apply(lambda x: f"{x:,.0f}")
            grouped["판매건수"] = grouped["판매건수"].apply(lambda x: f"{x:,}")
            if '평균할인율' in grouped.columns: grouped['평균할인율'] = grouped['평균할인율'].round(1)
            
            final_columns = ['그룹명', '판매건수', '판매금액', '금액비율(%)']
            if '평균할인율' in grouped.columns: final_columns.append('평균할인율')
            grouped = grouped[final_columns]
            grouped = grouped[grouped['판매건수'] != '0'] # 건수 0인 행 제외

    # ==================================================================
    # [수정] '주요 거래처 TOP20' 데이터 생성 로직
    # ==================================================================
    top_clients = pd.DataFrame()
    fixed_top_clients_list = [
        '(주)피쓰리오토파츠', '(주)제이피파츠', '(주)인터카스코리아', '(주)에이치에스모터스', '(주)카랑', 
        '(주)코리아오토파츠', '(주)붕붕', '(주)올림픽오토파트', '(주)씨유파츠', '(주)에픽오토파츠', 
        '(주)오케이파츠', '성진무역(주)', '(주)필립오토서비스', '(주)씨엘파츠' , '제파인터네셔널트레이딩', 
        '(주)인비전스', '이지파츠', '(주)베스트모터스', '(주)전우에이피에스(APS)승용', '(주)문오토'
    ]
    if '거래처명' in df_confirmed.columns and '금액' in df_confirmed.columns and not df_confirmed.empty:
        sales_by_client = df_confirmed.groupby("거래처명")["금액"].sum()
        total_sales_for_clients = df_confirmed["금액"].sum()
        
        top_clients_with_raw_amount = pd.DataFrame({'거래처명': fixed_top_clients_list})
        top_clients_with_raw_amount['금액'] = top_clients_with_raw_amount['거래처명'].map(sales_by_client).fillna(0)
        top20_raw_total = top_clients_with_raw_amount['금액'].sum()
        
        # 정렬을 제거하여 코드에 명시된 순서대로 고정
        top_clients = top_clients_with_raw_amount
        
        top_clients["판매비율(%)"] = top_clients["금액"].apply(lambda x: int(round(100 * x / total_sales_for_clients)) if total_sales_for_clients > 0 else 0)
        top_clients["판매금액"] = top_clients["금액"].apply(lambda x: f"{x:,.0f}")
        top_clients = top_clients[['거래처명', '판매금액', '판매비율(%)']]
    
    # '할인율 상세', '미판매 상세' 데이터
    def create_detail_list(df, amount_col_name):
        if '그룹명' not in df.columns or '품번' not in df.columns or '금액' not in df.columns or df.empty:
            return pd.DataFrame()
        agg_spec = {'금액': ['sum', 'count']}
        if '할인율' in df.columns: agg_spec['할인율'] = 'mean'
        detail = df.groupby(['그룹명', '품번']).agg(agg_spec)
        if '할인율' in df.columns: detail.columns = [amount_col_name, '조회수', '평균할인율']
        else: detail.columns = [amount_col_name, '조회수']
        detail = detail.reset_index()
        if '평균할인율' in detail.columns: detail['평균할인율'] = detail['평균할인율'].round(1)
        detail[amount_col_name] = detail[amount_col_name].apply(lambda x: f"{x:,.0f}")
        detail['품번'] = detail['품번'].astype(str)
        final_cols = ['그룹명', '품번', amount_col_name, '조회수']
        if '평균할인율' in detail.columns: final_cols.append('평균할인율')
        detail = detail[final_cols]
        if '조회수' in detail.columns: detail = detail.sort_values(by='조회수', ascending=False)
        return detail

    discount_detail = create_detail_list(df_confirmed, '총판매금액')
    unsold_detail = create_detail_list(df_unconfirmed_stock, '총미판매금액')

    # '미판매 요약' 데이터 (수정된 함수 호출)
    unsold_summary = create_unsold_summary(df_unconfirmed_stock)

    # '재고X 요약' 데이터
    nostock_list_df, nostock_summary_df = pd.DataFrame(), pd.DataFrame()
    if not df_unconfirmed_nostock.empty and '그룹명_재고X' in df_unconfirmed_nostock.columns and '품번' in df_unconfirmed_nostock.columns:
        nostock_list_df = df_unconfirmed_nostock.groupby(['그룹명_재고X', '품번']).size().reset_index(name='조회수')
        nostock_list_df.rename(columns={'그룹명_재고X': '그룹명'}, inplace=True)
        nostock_list_df = nostock_list_df.sort_values(by='조회수', ascending=False).reset_index(drop=True)
        
        nostock_summary_df = nostock_list_df.groupby('그룹명')['조회수'].sum().reset_index()
        nostock_summary_df = nostock_summary_df.rename(columns={'조회수': '총 조회건수'})
        nostock_summary_df = nostock_summary_df.sort_values(by='총 조회건수', ascending=False).reset_index(drop=True)
        
        total_inquiries = nostock_summary_df['총 조회건수'].sum()
        total_row = pd.DataFrame([{'그룹명': '총합', '총 조회건수': total_inquiries}])
        nostock_summary_df = pd.concat([nostock_summary_df, total_row], ignore_index=True)
    
    # --- 엑셀에 데이터 쓰기 ---
    with pd.ExcelWriter(output_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        duplicate_detail.to_excel(writer, sheet_name="중복제거 상세", index=False)
        data_cleaning_summary.to_excel(writer, sheet_name="데이터 정제 과정", index=False)
        summary_df.to_excel(writer, sheet_name="구분 요약", index=False)
        if not grouped.empty: grouped.to_excel(writer, sheet_name="판매 요약", index=False)
        if not top_clients.empty: top_clients.to_excel(writer, sheet_name="주요 거래처 TOP20", index=False)
        if not discount_detail.empty: discount_detail.to_excel(writer, sheet_name="할인율 상세", index=False)
        if not unsold_detail.empty: unsold_detail.to_excel(writer, sheet_name="미판매 상세", index=False)
        if not unsold_summary.empty: unsold_summary.to_excel(writer, sheet_name="미판매 요약", index=False)
        if not nostock_list_df.empty: nostock_list_df.to_excel(writer, sheet_name="재고X 요약", index=False)

    if not nostock_summary_df.empty:
        try:
            wb = load_workbook(output_path)
            ws = wb["재고X 요약"]
            rows = dataframe_to_rows(nostock_summary_df, index=False, header=True)
            for r_idx, row in enumerate(rows, 1):
                for c_idx, value in enumerate(row, 5): # E열(5)부터 시작
                    ws.cell(row=r_idx, column=c_idx, value=value)
            wb.save(output_path)
        except Exception as e:
            print(f"[ERROR] '재고X 요약' 시트에 요약 테이블 추가 중 오류 발생: {e}")

    # --- 차트 생성 및 대시보드 꾸미기 ---
    print("차트 생성 및 대시보드 구성 중...")
    wb = load_workbook(output_path)
    ws_dashboard = wb["대시보드"]

    title_cell = ws_dashboard.cell(row=1, column=2, value=f"웹로그 분석 - 대시보드 {title_date_part.replace('.', '/')}")
    ws_dashboard.merge_cells(start_row=1, start_column=2, end_row=2, end_column=15)
    title_cell.font = Font(size=20, bold=True)
    title_cell.alignment = Alignment(horizontal='center', vertical='center')

    kpi_title_font = Font(bold=True, size=10)
    kpi_value_font = Font(bold=True, size=14, color='0070C0')
    kpi_align = Alignment(horizontal='center', vertical='center')
    kpi_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    thin_side = Side(style='thin')
    kpi_data = {'총 조회건수': f'{total_count:,} 건', '총 판매건수': f'{len(df_confirmed):,} 건', '총 판매금액': f'{int(confirmed_amount):,} 원'}
    for i, (title, value) in enumerate(kpi_data.items()):
        col_start = 3 + (i * 4)
        col_end = col_start + 2
        ws_dashboard.merge_cells(start_row=3, start_column=col_start, end_row=3, end_column=col_end)
        ws_dashboard.merge_cells(start_row=4, start_column=col_start, end_row=4, end_column=col_end)
        title_cell = ws_dashboard.cell(row=3, column=col_start, value=title)
        title_cell.font = kpi_title_font
        title_cell.alignment = kpi_align
        title_cell.fill = kpi_fill
        value_cell = ws_dashboard.cell(row=4, column=col_start, value=value)
        value_cell.font = kpi_value_font
        value_cell.alignment = kpi_align
        value_cell.fill = kpi_fill
        if '원' in str(value): value_cell.number_format = '#,##0"원"'
        for row in range(3, 5):
            for col in range(col_start, col_end + 1):
                cell = ws_dashboard.cell(row=row, column=col)
                cell.border = Border(top=thin_side if row == 3 else cell.border.top, bottom=thin_side if row == 4 else cell.border.bottom, left=thin_side if col == col_start else cell.border.left, right=thin_side if col == col_end else cell.border.right)

    histogram_data = {}
    if '그룹명' in df_confirmed.columns and '할인율' in df_confirmed.columns and len(df_confirmed) > 0:
        print("브랜드별 히스토그램 생성 중...")
        # 고정된 브랜드 순서로 히스토그램 생성
        for brand in BRAND_ORDER:
            if brand in df_confirmed['그룹명'].unique():
                brand_data = df_confirmed[df_confirmed["그룹명"] == brand]["할인율"]
                if len(brand_data) > 1: # 데이터가 하나만 있으면 std 계산 불가
                    histogram_data[brand] = brand_data
                    create_histogram(brand_data, f"{brand}", f"charts/dashboard_hist_{brand}.png", brand, size=(HISTOGRAM_CONFIG['width']/75, HISTOGRAM_CONFIG['height']/75))
                    create_histogram(brand_data, f"{brand}", f"histograms/{brand}_할인율_히스토그램.png", brand, size=(6, 3.75))
    
    chart_files = {}
    if not summary_df.empty:
        chart_files['summary'] = create_chart([float(str(p).replace(",", "")) for p in summary_df['건수비율(%)'].tolist()], summary_df['구분'].tolist(), "구분별 건수 비율", "charts/summary_pie_chart.png", size=(5, 4))
    
    if not grouped.empty and '그룹명' in df_confirmed.columns and '금액' in df_confirmed.columns and not df_confirmed.empty:
        brand_amounts = df_confirmed.groupby("그룹명")["금액"].sum()
        
        all_brands_in_data = brand_amounts.index.tolist()
        other_brands = [b for b in all_brands_in_data if b not in BRAND_ORDER and b != 'etc.']
        final_brand_order = BRAND_ORDER + sorted(other_brands) + (['etc.'] if 'etc.' in all_brands_in_data else [])
        
        brand_amounts = brand_amounts.reindex(final_brand_order).dropna()

        chart_files['brand'] = create_chart(brand_amounts.values.tolist(), brand_amounts.index.tolist(), "브랜드별 매출 비율", "charts/brand_pie_chart.png", size=(5, 4), label_fontsize=10)
    
    if not top_clients.empty:
        pie_data = [top20_raw_total, total_sales_for_clients - top20_raw_total]
        chart_files['client'] = create_chart(pie_data, ["주요 20개사", "기타"], "주요 거래처 매출 비율", "charts/client_pie_chart.png", size=(5, 4))


    for chart_key, config in DASHBOARD_CHART_CONFIG.items():
        if chart_key in chart_files: insert_image_to_excel(ws_dashboard, chart_files[chart_key], config['position'], config['width'], config['height'])
    
    all_positions = HISTOGRAM_CONFIG['positions_row1'] + HISTOGRAM_CONFIG['positions_row2']
    # 고정된 브랜드 순서로 히스토그램 삽입
    for i, brand in enumerate(BRAND_ORDER):
        if brand in histogram_data:
            if i < len(all_positions):
                insert_image_to_excel(ws_dashboard, f"charts/dashboard_hist_{brand}.png", all_positions[i], HISTOGRAM_CONFIG['width'], HISTOGRAM_CONFIG['height'])

    if os.path.exists("로고.png"): insert_image_to_excel(ws_dashboard, "로고.png", 'A1', 80, 80)
    ws_dashboard.page_setup.orientation = ws_dashboard.ORIENTATION_LANDSCAPE
    ws_dashboard.page_setup.fitToPage = True
    ws_dashboard.page_setup.fitToWidth = 1
    ws_dashboard.page_setup.fitToHeight = 0
    ws_dashboard.print_area = 'A1:P39'

    # 페이지 여백 설정 (단위: 인치)
    ws_dashboard.page_margins.left = 0.5
    ws_dashboard.page_margins.right = 0.5
    ws_dashboard.page_margins.top = 0
    ws_dashboard.page_margins.bottom = 0
    ws_dashboard.page_margins.header = 0
    ws_dashboard.page_margins.footer = 0


    if 'summary' in chart_files: insert_image_to_excel(wb["구분 요약"], chart_files['summary'], f"A{wb['구분 요약'].max_row + 3}")
    if 'brand' in chart_files: insert_image_to_excel(wb["판매 요약"], chart_files['brand'], f"A{wb['판매 요약'].max_row + 3}")
    if not top_clients.empty:
        ws_client = wb["주요 거래처 TOP20"]
        top20_percentage = (top20_raw_total / total_sales_for_clients) * 100 if total_sales_for_clients > 0 else 0
        plt.figure(figsize=(7.5, 6))
        pie_data = [top20_raw_total, total_sales_for_clients - top20_raw_total]
        autopct_labels = [f"주요 20개사\n{top20_percentage:.0f}%", f"기타\n{100 - top20_percentage:.0f}%"]
        def make_autopct(labels):
            def my_autopct(pct):
                my_autopct.counter += 1
                return labels[my_autopct.counter - 1]
            my_autopct.counter = 0
            return my_autopct
        plt.pie(pie_data, autopct=make_autopct(autopct_labels), labels=None, colors=['#4A90E2', '#d3d3d3'], startangle=90, textprops={'fontsize': 15, 'fontweight': 'bold'})
        plt.title("주요 거래처 매출 비율 (전체 매출 대비)", fontsize=15, fontweight='bold', pad=15)
        plt.axis('equal'); plt.tight_layout()
        detailed_client_chart = "charts/detailed_client_pie_chart.png"
        plt.savefig(detailed_client_chart, dpi=300, bbox_inches='tight', transparent=True); plt.close()
        insert_image_to_excel(ws_client, detailed_client_chart, f"A{ws_client.max_row + 3}")
        ws_client['E1'] = "매출 비율 상세:"
        ws_client['E2'] = f"주요 20개사: {top20_percentage:.0f}% ({top20_raw_total:,.0f}원)"
        ws_client['E3'] = f"기타 고객사: {100 - top20_percentage:.0f}% ({total_sales_for_clients - top20_raw_total:,.0f}원)"
        ws_client['E4'] = f"전체 매출: 100% ({total_sales_for_clients:,.0f}원)"

    if not unsold_summary.empty and len(df_unconfirmed_stock) > 0:
        unsold_brand_amounts = df_unconfirmed_stock.groupby("그룹명")["금액"].sum().sort_values(ascending=False)
        unsold_chart_path = create_chart(unsold_brand_amounts.values.tolist(), unsold_brand_amounts.index.tolist(), "미판매 브랜드별 금액 비율", "charts/unsold_brand_pie_chart.png", size=(5, 4), label_fontsize=10)
        insert_image_to_excel(wb["미판매 요약"], unsold_chart_path, f"A{wb['미판매 요약'].max_row + 3}")
    
    if histogram_data:
        ws_hist = wb["히스토그램"]
        img_row = 1; histogram_summary_data = []
        # 고정된 브랜드 순서로 히스토그램 및 요약 데이터 생성
        for brand in BRAND_ORDER:
            if brand in histogram_data:
                data = histogram_data[brand]
                insert_image_to_excel(ws_hist, f"histograms/{brand}_할인율_히스토그램.png", f"A{img_row}", 450, 300)
                nonzero = data[data > 0]
                histogram_summary_data.append({"브랜드": brand, "건수": len(data), "평균할인율": round(data.mean(), 1), "중앙값": round(data.median(), 1), "최대할인율": round(data.max(), 1), "최소할인율": round(nonzero.min(), 1) if len(nonzero) > 0 else 0, "표준편차": round(data.std(), 1)})
                img_row += 15
        
        ws_hist['I1'] = "브랜드별 할인율 요약"; ws_hist['I1'].font = Font(bold=True)
        headers = ["브랜드", "건수", "평균할인율", "중앙값", "최대할인율", "최소할인율(0제외)", "표준편차"]
        for col_idx, header in enumerate(headers, 9): ws_hist.cell(row=2, column=col_idx, value=header).font = Font(bold=True)
        for row_idx, data_row in enumerate(histogram_summary_data, 3):
            for col_idx, key in enumerate(["브랜드", "건수", "평균할인율", "중앙값", "최대할인율", "최소할인율", "표준편차"], 9):
                ws_hist.cell(row=row_idx, column=col_idx, value=data_row[key])

    
    sheet_columns_map = {
        "구분 요약": ['B', 'C', 'D', 'E'], "판매 요약": ['B', 'C', 'D', 'E'], "주요 거래처 TOP20": ['B', 'C'],
        "할인율 상세": ['C', 'D', 'E'], "미판매 상세": ['C', 'D', 'E'], "미판매 요약": ['B', 'C', 'D', 'E'],
        "재고X 요약": ['C', 'F'], "중복제거 상세": ['B']
    }
    apply_excel_formatting(wb, sheet_columns_map)

    
    sum_info = {
        "구분 요약": {"cols_to_sum": ["건수", "총금액"], "label_col": "A"}, "판매 요약": {"cols_to_sum": ["판매건수", "판매금액"], "label_col": "A"},
        "주요 거래처 TOP20": {"cols_to_sum": ["판매금액"], "label_col": "A"}, "미판매 요약": {"cols_to_sum": ["미판매건수", "미판매금액"], "label_col": "A"},
        "할인율 상세": {"cols_to_sum": ["총판매금액", "조회수"], "label_col": "A"}, "미판매 상세": {"cols_to_sum": ["총미판매금액", "조회수"], "label_col": "A"}
    }
    for sheet_name, info in sum_info.items():
        if sheet_name not in wb.sheetnames: continue
        ws = wb[sheet_name]
        if ws.max_row > 0 and ws.cell(row=ws.max_row, column=column_index_from_string(info["label_col"])).value == "총합": continue
        sum_row_idx = ws.max_row + 1; cols_to_sum_info = {}
        for col_name in info["cols_to_sum"]:
            target_col_index = None
            for col in range(1, ws.max_column + 1):
                if ws.cell(row=1, column=col).value == col_name:
                    target_col_index = col; break
            if target_col_index is None: continue
            total = 0
            for row in range(2, sum_row_idx):
                cell_value = ws.cell(row=row, column=target_col_index).value
                try:
                    if isinstance(cell_value, str): total += float(cell_value.replace(",", ""))
                    elif isinstance(cell_value, (int, float)): total += cell_value
                except (ValueError, TypeError): continue
            cols_to_sum_info[target_col_index] = total
        if not cols_to_sum_info: continue
        label_cell = ws.cell(row=sum_row_idx, column=column_index_from_string(info["label_col"]), value="총합")
        label_cell.font = Font(bold=True)
        for col_idx, total_value in cols_to_sum_info.items():
            sum_cell = ws.cell(row=sum_row_idx, column=col_idx, value=int(round(total_value)))
            sum_cell.number_format = '#,##0'; sum_cell.font = Font(bold=True)

    for sheet_name in ["중복제거 상세", "히스토그램"]:
        if sheet_name in wb.sheetnames: wb[sheet_name].sheet_state = 'hidden'
    
    if ws_dashboard.views:
      ws_dashboard.views.sheetView[0].showGridLines = False
    else:
        new_view = SheetView(showGridLines=False)
        ws_dashboard.views.sheetView = [new_view]

    wb.save(output_path)


    print(f"\n=== 분석 완료! ===")
    print(f"결과 파일: {output_path}")

    if total_removed_count > 0 and original_count > 0: print(f"중복 제거율: {round(100*total_removed_count/original_count, 1)}%")

    # 분석에 사용된 로컬 파일까지 정리
    cleanup_files(processed_file_path)
    
    try:
        # 결과 파일을 절대 경로로 변환하여 실행
        os.startfile(os.path.abspath(output_path))
    except:
        print(f"\n파일을 수동으로 열어주세요: {os.path.abspath(output_path)}")

def cleanup_files(processed_file_path=None):
    """분석 과정에서 생긴 불필요한 파일과 폴더를 정리하는 함수"""
    print("임시 파일 및 폴더 정리 중...")
    
    for folder in ["charts", "histograms"]:
        if os.path.isdir(folder):
            try:
                shutil.rmtree(folder)
                print(f"[INFO] 임시 폴더 삭제 완료: {folder}")
            except Exception as e:
                print(f"[WARNING] 임시 폴더 삭제 실패 ({folder}/): {e}")

    # 분석에 사용된 기초 데이터 파일(로컬 복사본) 삭제
    if processed_file_path and os.path.exists(processed_file_path):
        try:
            os.remove(processed_file_path)
            print(f"[INFO] 분석에 사용된 데이터 파일 삭제 완료: {processed_file_path}")
        except Exception as e:
            print(f"[WARNING] 분석 데이터 파일 삭제 실패: {e}")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n프로그램 실행 중 오류가 발생했습니다: {e}")
        import traceback
        traceback.print_exc()
    #input("\n아무 키나 누르면 종료됩니다...")