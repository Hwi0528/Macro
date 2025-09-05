import pandas as pd
import os
from datetime import datetime
import matplotlib.pyplot as plt

# === 1. 파일 경로 설정 ===
orders_path = "250905_수주리스트.xls"
local_path = "내자 입고리스트.xls"

# === 2. 엑셀 불러오기 ===
orders_df = pd.read_excel(orders_path)
local_df = pd.read_excel(local_path)

# === 3. 내자 품목 리스트 (내자 입고리스트 H열) ===
local_items = set(local_df.iloc[:, 7].dropna().astype(str))  # H열 → index 7

# === 4. 수주리스트 정제 ===
orders_df.rename(columns={
    orders_df.columns[9]: "품목",     # J열
    orders_df.columns[15]: "구분",    # P열
    orders_df.columns[12]: "품목군"   # M열
}, inplace=True)

# 구분 덮어쓰기 (내자 품목이면 '센터')
def classify_category(row):
    item = str(row["품목"])
    if item in local_items:
        return "센터"
    return row["구분"]

orders_df["구분"] = orders_df.apply(classify_category, axis=1)

# === 5. 브랜드 정규화 (품목군 기준) ===
def standardize_brand(name):
    if pd.isna(name) or str(name).strip() == '':
        return 'etc.'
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

# === 6. KPI (총 판매건수 / 총 판매금액) ===
total_sales_count = len(orders_df)
total_sales_amount = orders_df["금액"].sum()

# === 7. 요약 계산 ===
def add_percentage(df, col_name="금액"):
    total = df[col_name].sum()
    df["비율(%)"] = (df[col_name] / total * 100).round(1)
    return df

# (1) 구분별 요약
summary = orders_df.groupby("구분")["금액"].sum().reset_index()
summary = add_percentage(summary)

# (2) 브랜드별 요약
brand_summary = orders_df.groupby("브랜드")["금액"].sum().reset_index()
brand_summary = add_percentage(brand_summary)

# (3) 주요 거래처 요약
client_summary = orders_df.groupby("거래처명")["금액"].sum().reset_index()

fixed_top_clients_list = [
    '(주)피쓰리오토파츠','(주)제이피파츠','(주)인터카스코리아','(주)에이치에스모터스','(주)카랑',
    '(주)코리아오토파츠','(주)붕붕','(주)올림픽오토파트','(주)씨유파츠','(주)에픽오토파츠',
    '(주)오케이파츠','성진무역(주)','(주)필립오토서비스','(주)씨엘파츠','제파인터네셔널트레이딩',
    '(주)인비전스','이지파츠','(주)베스트모터스','(주)전우에이피에스(APS)승용','(주)문오토'
]
top_clients = pd.DataFrame({'거래처명': fixed_top_clients_list})
top_clients = top_clients.merge(client_summary, on="거래처명", how="left").fillna(0)
top_clients = add_percentage(top_clients, "금액")

# === 8. 시각화 ===
plt.rcParams.update({'font.family': 'Malgun Gothic'})  # 한글 폰트

def make_pie(df, labels_col, values_col, title, filename):
    plt.figure(figsize=(6,6))
    plt.pie(df[values_col], labels=df[labels_col],
            autopct='%1.1f%%', startangle=140)
    plt.title(title)
    plt.savefig(filename, bbox_inches="tight")
    plt.close()

make_pie(summary, "구분", "금액", "구분별 매출 비율", "summary_pie.png")
make_pie(brand_summary, "브랜드", "금액", "브랜드별 매출 비율", "brand_pie.png")
make_pie(top_clients, "거래처명", "금액", "주요 거래처 매출 비율", "clients_pie.png")

# === 9. 결과 저장 경로 ===
today = datetime.today()
filename_part = today.strftime("%y%m%d")
year_month_folder = f"{today.strftime('%y')}년{today.strftime('%m')}월"

network_base_dir = r"\\Desktop-qhg1qp1\PMDT\31. 수주 분석데이터"
output_dir = os.path.join(network_base_dir, year_month_folder)
os.makedirs(output_dir, exist_ok=True)

output_path = os.path.join(output_dir, f"{filename_part}_수주리스트_요약.xlsx")

# === 10. 저장 ===
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    # KPI 시트
    pd.DataFrame({
        "항목": ["총 판매건수", "총 판매금액"],
        "값": [total_sales_count, total_sales_amount]
    }).to_excel(writer, sheet_name="KPI", index=False)

    summary.to_excel(writer, sheet_name="구분 요약", index=False)
    brand_summary.to_excel(writer, sheet_name="브랜드 요약", index=False)
    top_clients.to_excel(writer, sheet_name="주요 거래처", index=False)
    orders_df.to_excel(writer, sheet_name="원본+구분", index=False)

print(f"✅ Dashboard 스타일 수주리스트 요약 완료 → {output_path}")
