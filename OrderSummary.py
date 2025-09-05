# -*- coding: utf-8 -*-
import pandas as pd
import os
from datetime import datetime
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Border, Side, Font, Alignment, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter

# === 1. 파일 경로 설정 ===
orders_path = "250905_수주리스트.xls"
local_path = "내자 입고리스트.xls"
output_dir_name = "수주 분석데이터"
logo_file = "로고.png"

# === 2. 엑셀 불러오기 ===
try:
    orders_df = pd.read_excel(orders_path)
    local_df = pd.read_excel(local_path)
except FileNotFoundError as e:
    print(f"오류: 파일을 찾을 수 없습니다. '{e.filename}'")
    exit()

# === 3. 내자 품목 리스트 ===
local_items = set(local_df.iloc[:, 7].dropna().astype(str))

# === 4. 수주리스트 정제 ===
client_column_index = 4
item_column_index = 9
amount_column_index = 27
group_column_index = 12
category_column_index = 15

df_processed = pd.DataFrame()
df_processed['거래처명'] = orders_df.iloc[:, client_column_index].astype(str)
df_processed['품목'] = orders_df.iloc[:, item_column_index].astype(str)
df_processed['구분'] = orders_df.iloc[:, category_column_index].astype(str)
df_processed['품목군'] = orders_df.iloc[:, group_column_index].astype(str)
df_processed['금액'] = pd.to_numeric(orders_df.iloc[:, amount_column_index], errors='coerce').fillna(0)

company_map = {
    '디에스(DS)오토파츠': '(주)대신오토파츠', '비히클랩(주)': '제뉴인카앤파츠(주)', '바른오토파츠': '(주)오케이파츠',
    '코스믹스테이트(주) (COSMIC STATE)': '(주)제이피파츠', '(주)인터카스 코리아': '(주)인터카스코리아',
    '(주)인터카스코리아': '(주)인터카스코리아', '(주)에이치에스모터스': '(주)에이치에스모터스', '에이치에스오토파츠(주)': '(주)에이치에스모터스',
    '(주)대신오토파츠': '(주)대신오토파츠', '(주)대신오토파츠.대구': '(주)대신오토파츠', '제뉴인카앤파츠(주)': '제뉴인카앤파츠(주)',
    '(주)마이게러지': '제뉴인카앤파츠(주)', '(주)스피드메이트수원센터': '(주)스피드메이트수원센터', '에스엠(SM)오토파츠': '(주)스피드메이트수원센터',
    '(주)오케이파츠': '(주)오케이파츠', '(주)제이피파츠': '(주)제이피파츠', 'MJ파츠': '(MJ)파츠', '(MJ)파츠': '(MJ)파츠', '전우APS': '(주)전우에이피에스(APS)승용'
}
df_processed['거래처명'] = df_processed['거래처명'].replace(company_map)
df_processed = df_processed[df_processed['금액'] > 0].copy()

if df_processed.empty:
    print("🚨 처리할 데이터가 없습니다! 엑셀 파일의 열 번호를 확인해주세요.")
    exit()

orders_df = df_processed

def classify_category(row):
    if row["품목"] in local_items:
        return "센터"
    return row["구분"]
orders_df["구분"] = orders_df.apply(classify_category, axis=1)

# === 5. 브랜드 정규화 ===
def standardize_brand(name):
    if pd.isna(name) or str(name).strip() == '': return 'etc.'
    name_str = str(name).upper()
    clean = "".join([c for c in name_str if c.isalnum()])
    if "AUDI" in clean: return "AUDI"
    if "BMW" in clean or "MINI" in clean: return "BMW"
    if "BENZ" in clean: return "BENZ"
    if "HONDA" in clean: return "HONDA"
    if "JAGUAR" in clean or "LANDROVER" in clean: return "JAGLR"
    if "TOYOTA" in clean or "LEXUS" in clean: return "TOYOTA"
    if "VW" in clean or "VOLKSWAGEN" in clean: return "VW"
    return "etc."
orders_df["브랜드"] = orders_df["품목군"].apply(standardize_brand)

# === 6. KPI 계산 ===
total_sales_count = len(orders_df)
total_sales_amount = orders_df["금액"].sum()

# === 7. 요약 계산 ===
def add_percentage(df, col_name="금액"):
    total = df[col_name].sum()
    df["비율(%)"] = (df[col_name] / total * 100).round(0).astype(int) if total > 0 else 0
    return df

def add_percentage_from_total(df, total_amount, col_name="금액"):
    df["비율(%)"] = (df[col_name] / total_amount * 100).round(0).astype(int) if total_amount > 0 else 0
    return df

summary = orders_df.groupby("구분")["금액"].sum().reset_index()
summary = add_percentage(summary)

brand_summary = orders_df.groupby("브랜드")["금액"].sum().reset_index()
brand_summary = add_percentage(brand_summary)

client_summary_full = orders_df.groupby("거래처명")["금액"].sum().reset_index()
fixed_top_clients_list = [
    '(주)피쓰리오토파츠','(주)제이피파츠','(주)인터카스코리아','(주)에이치에스모터스','(주)카랑',
    '(주)코리아오토파츠','(주)붕붕','(주)올림픽오토파트','(주)씨유파츠','(주)에픽오토파츠',
    '(주)오케이파츠','성진무역(주)','(주)필립오토서비스','(주)씨엘파츠','제파인터네셔널트레이딩',
    '(주)인비전스','이지파츠','(주)베스트모터스','(주)전우에이피에스(APS)승용','(주)문오토'
]
top_clients = pd.DataFrame({'거래처명': fixed_top_clients_list})
top_clients = top_clients.merge(client_summary_full, on="거래처명", how="left").fillna(0)
top_clients = add_percentage_from_total(top_clients, total_sales_amount, "금액")

def add_total_row(df, label_col):
    if df.empty: return df
    total_amount = df['금액'].sum()
    total_percentage = df['비율(%)'].sum()
    total_row = pd.DataFrame({label_col: ['총합'], '금액': [total_amount], '비율(%)': [total_percentage]})
    return pd.concat([df, total_row], ignore_index=True)

summary = add_total_row(summary, '구분')
brand_summary = add_total_row(brand_summary, '브랜드')
top_clients = add_total_row(top_clients, '거래처명')

# === 8. 시각화 (최종 수정) ===
plt.rcParams.update({'font.family': 'Malgun Gothic', 'axes.unicode_minus': False})
def make_pie(df, labels_col, values_col, title, filename):
    # [MODIFIED] 찌그러짐 방지를 위해 정방형 사이즈 사용
    plt.figure(figsize=(7, 7))
    df_for_chart = df[(df[labels_col] != '총합') & (df[values_col] > 0)]
    if df_for_chart.empty:
        print(f"'{title}' 차트 생성 데이터 없음.")
        return False

    data = df_for_chart[values_col]
    labels = df_for_chart[labels_col]
    colors = plt.cm.Paired(range(len(data)))

    # [MODIFIED] 라벨과 %가 함께 안쪽에 표시되도록 하는 함수
    def autopct_func(pct):
        total = sum(data)
        for item, label in zip(data, labels):
            if abs(100 * item / total - pct) < 0.1:
                return f'{label}\n{pct:.0f}%'
        return f'{pct:.0f}%'

    wedges, texts, autotexts = plt.pie(
        data,
        autopct=autopct_func, # 라벨+퍼센트 안쪽 표시
        startangle=90,
        colors=colors,
        textprops={'fontsize': 10, 'fontweight': 'bold'} # 기본 텍스트 속성
    )

    # [MODIFIED] 완벽한 원형을 위한 설정
    plt.axis('equal')

    # 배경색에 따라 라벨 색상 자동 조정
    for i, autotext in enumerate(autotexts):
        wedge_color = wedges[i].get_facecolor()
        luminance = (0.299 * wedge_color[0] + 0.587 * wedge_color[1] + 0.114 * wedge_color[2])
        autotext.set_color('white' if luminance < 0.5 else 'black')

    plt.title(title, fontsize=12, fontweight='bold', pad=10)
    plt.savefig(filename, bbox_inches="tight", transparent=True)
    plt.close()
    return True

os.makedirs("charts", exist_ok=True)
chart_files = {'summary': "charts/summary_pie.png", 'brand': "charts/brand_pie.png", 'clients': "charts/clients_pie.png"}
make_pie(summary, "구분", "금액", "구분별 매출 비율", chart_files['summary'])
make_pie(brand_summary, "브랜드", "금액", "브랜드별 매출 비율", chart_files['brand'])
top_clients_sum = top_clients[top_clients['거래처명'] != '총합']['금액'].sum()
others_sum = total_sales_amount - top_clients_sum
pie_data_clients = pd.DataFrame({'구분': ['주요 20개사', '기타'], '금액': [top_clients_sum, others_sum]})
make_pie(pie_data_clients, "구분", "금액", "주요 거래처 매출 비율", chart_files['clients'])

# === 9. 결과 저장 경로 ===
today = datetime.today()
filename_part = today.strftime("%y%m%d")
year_month_folder = f"{today.strftime('%y')}년{today.strftime('%m')}월"
base_dir = os.getcwd()
output_dir = os.path.join(base_dir, output_dir_name, year_month_folder)
os.makedirs(output_dir, exist_ok=True)
output_path = os.path.join(output_dir, f"{filename_part}_수주리스트_요약.xlsx")

# === 10. 엑셀 서식 적용 함수 ===
def apply_excel_formatting(writer):
    workbook = writer.book
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    total_font = Font(bold=True)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        if worksheet.max_row == 0: continue
        if sheet_name != '대시보드':
            for cell in worksheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal='center', vertical='center')
            for row in worksheet.iter_rows():
                for cell in row:
                    cell.border = thin_border
            for col_idx in range(1, worksheet.max_column + 1):
                column_letter = get_column_letter(col_idx)
                max_length = 0
                for cell in worksheet[column_letter]:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except: pass
                adjusted_width = (max_length + 2) * 1.2
                worksheet.column_dimensions[column_letter].width = adjusted_width

        if sheet_name not in ["대시보드", "KPI", "원본+구분"]:
            for row_idx, row in enumerate(worksheet.iter_rows(min_row=2), start=2):
                for cell in row:
                    if worksheet.cell(row=row_idx, column=1).value == '총합':
                        cell.font = total_font
                    if isinstance(cell.value, (int, float)):
                        if "비율" in str(worksheet.cell(row=1, column=cell.column).value):
                            cell.number_format = '0"%"'
                        else:
                            cell.number_format = '#,##0'
                        cell.alignment = Alignment(horizontal='right', vertical='center')
                    elif isinstance(cell.value, str):
                         cell.alignment = Alignment(horizontal='left', vertical='center')

# === 11. 대시보드 생성 및 엑셀 파일 저장 ===
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    kpi_df = pd.DataFrame({"항목": ["총 판매건수", "총 판매금액"], "값": [total_sales_count, total_sales_amount]})
    kpi_df.to_excel(writer, sheet_name="KPI", index=False)
    summary.to_excel(writer, sheet_name="구분 요약", index=False)
    brand_summary.to_excel(writer, sheet_name="브랜드 요약", index=False)
    top_clients.to_excel(writer, sheet_name="주요 거래처", index=False)
    orders_df.to_excel(writer, sheet_name="원본+구분", index=False)
    
    def create_dashboard(writer, kpi_data, chart_files):
        wb = writer.book
        ws = wb.create_sheet("대시보드", 0)
        title_font = Font(size=20, bold=True)
        kpi_title_font = Font(bold=True, size=11)
        kpi_value_font = Font(bold=True, size=14, color='0070C0')
        center_align = Alignment(horizontal='center', vertical='center')
        kpi_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
        thin_side = Side(style='thin')
        kpi_border = Border(top=thin_side, bottom=thin_side, left=thin_side, right=thin_side)
        
        title_cell = ws.cell(row=1, column=2, value=f"수주 분석 - 대시보드 ({today.strftime('%y/%m/%d')})")
        ws.merge_cells('B1:M2')
        title_cell.font = title_font
        title_cell.alignment = center_align

        for i, (title, value) in enumerate(kpi_data.items()):
            col_start = 4 + (i * 4)
            col_end = col_start + 2
            ws.merge_cells(start_row=3, start_column=col_start, end_row=3, end_column=col_end)
            ws.merge_cells(start_row=4, start_column=col_start, end_row=4, end_column=col_end)
            title_cell = ws.cell(row=3, column=col_start, value=title)
            title_cell.font = kpi_title_font; title_cell.alignment = center_align; title_cell.fill = kpi_fill
            value_cell = ws.cell(row=4, column=col_start, value=value)
            value_cell.font = kpi_value_font; value_cell.alignment = center_align; value_cell.fill = kpi_fill
            value_cell.number_format = '#,##0'
            for row in range(3, 5):
                for col in range(col_start, col_end + 1):
                    ws.cell(row=row, column=col).border = kpi_border

        chart_positions = {'summary': 'B6', 'brand': 'G6', 'clients': 'L6'}
        for key, pos in chart_positions.items():
            if os.path.exists(chart_files[key]):
                img = XLImage(chart_files[key])
                img.width, img.height = 350, 350 # 정방형으로 수정
                ws.add_image(img, pos)

        if os.path.exists(logo_file):
            logo_img = XLImage(logo_file)
            logo_img.width, logo_img.height = 80, 80
            ws.add_image(logo_img, 'A1')

        ws.sheet_view.showGridLines = False

    kpi_data = {'총 판매건수': total_sales_count, '총 판매금액': total_sales_amount}
    create_dashboard(writer, kpi_data, chart_files)
    
    apply_excel_formatting(writer)

print(f"✅ Dashboard 스타일 수주리스트 요약 완료 → {output_path}")

# === 12. 생성된 파일 자동 실행 ===
try:
    os.startfile(os.path.abspath(output_path))
except Exception:
    print(f"\n파일을 수동으로 열어주세요: {os.path.abspath(output_path)}")
