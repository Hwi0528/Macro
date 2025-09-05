# -*- coding: utf-8 -*-
# 이 코드가 한글을 포함하고 있음을 알려주는 설정입니다.

"""
웹로그 분석 데이터 통합 v23.0 - 탭 상태 유지 및 UX 최종 개선
- 탭 전환 시 선택 값들이 초기화되는 문제 해결 (상태 유지 기능 추가)
- 기간 비교 탭 툴팁 가독성 개선 (기간별 그룹화)
- 기간 비교 탭 X축 경과일을 1부터 시작하도록 수정
- [수정] 일자 비교 탭 레이아웃 변경: 상단에 KPI 카드와 브랜드 비중 차트 동시 표시
- [수정] 기간 비교 탭을 일자 비교와 동일한 레이아웃으로 변경
"""

# =====================================================================================
# 라이브러리 임포트
# =====================================================================================
import pandas as pd  # 데이터 분석 및 조작을 위한 라이브러리
import numpy as np  # 수치 계산 및 배열 처리를 위한 라이브러리
from openpyxl import load_workbook  # 엑셀 파일 로드 및 수정을 위한 라이브러리
from openpyxl.utils import get_column_letter  # 엑셀 열 문자를 가져오는 유틸리티
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side  # 엑셀 스타일링을 위한 클래스
import os  # 운영체제와 상호작용하기 위한 라이브러리 (파일 경로, 디렉토리 등)
import glob  # 특정 패턴의 파일 목록을 가져오기 위한 라이브러리
from datetime import datetime, timedelta, date  # 날짜 및 시간 처리를 위한 라이브러리
import re  # 정규 표현식 처리를 위한 라이브러리
import warnings  # 경고 메시지 제어를 위한 라이브러리
import holidays  # 국가별 공휴일 정보를 다루는 라이브러리
import plotly.express as px  # 고수준 인터페이스를 제공하는 시각화 라이브러리
import plotly.graph_objects as go  # 상세한 제어가 가능한 시각화 라이브러리
from plotly.subplots import make_subplots  # 하나의 그림에 여러 그래프를 만들기 위한 기능
import dash  # 웹 대시보드 생성을 위한 프레임워크
from dash import Dash, dcc, html, Input, Output, State, callback_context  # Dash 구성 요소
import base64  # 이미지 파일을 인코딩하여 HTML에 포함시키기 위한 라이브러리
import webbrowser  # 웹 브라우저를 자동으로 열기 위한 라이브러리
from threading import Timer  # 지정된 시간 후 함수를 실행하기 위한 스레딩 라이브러리
from flask import request
import sys
import signal

# =====================================================================================
# 전역 설정
# =====================================================================================
warnings.filterwarnings("ignore")  # 불필요한 경고 메시지를 무시하도록 설정
INPUT_DIR = r"\\Desktop-qhg1qp1\PMDT\30. 웹로그 분석데이터"  # 분석할 데이터가 있는 폴더 경로
OUTPUT_FILENAME = "웹로그_추이분석_데이터_통합.xlsx" # 통합된 데이터가 저장될 엑셀 파일 이름
LOG_FILENAME = "processed_log.txt"  # 이미 처리된 파일 목록을 기록할 로그 파일 이름
LOGO_FILE = "로고.PNG"  # 대시보드에 표시될 로고 파일 이름
KEY_BRANDS = ['BMW', 'BENZ', 'VW', 'AUDI', 'TOYOTA', 'JAGLR', 'HONDA']  # 핵심 분석 대상 브랜드 목록
KEY_CLIENTS = [ # 핵심 분석 대상 거래처 목록
    '(주)피쓰리오토파츠', '(주)제이피파츠', '(주)인터카스코리아', '(주)에이치에스모터스', '(주)카랑',
    '(주)코리아오토파츠', '(주)붕붕', '(주)올림픽오토파트', '(주)씨유파츠', '(주)에픽오토파츠',
    '(주)오케이파츠', '성진무역(주)', '(주)필립오토서비스', '(주)씨엘파츠' , '제파인터네셔널트레이딩',
    '(주)인비전스', '이지파츠', '(주)베스트모터스', '(주)전우에이피에스(APS)승용', '(주)문오토'
]

CHART_COLORS = {
    # 메인 대시보드의 일별/주별 차트 색상
    'main_daily': {
        '판매금액': "#F18F01",       # 주황색 계열
        '조회건수': "#EF553B",       # 파란색 계열
        '판매건수': "#28A745",       # 녹색 계열
        '증가율텍스트': "#BF6D00"
    },
    'main_weekly': {
        '판매금액': "#357ABD"        # 진한 파란색 계열
    },
    # 비교 탭의 A 기간, B 기간 대표 색상
    'comparison': {
        'period_a': '#ff7f0e',  # A 기간 대표 색상
        'period_b': "#357ABD",  # B 기간 대표 색상
    },
    # 기간 비교 탭의 다중 라인 색상 (A/B 대표 색상 기반)
    'periodic_lines': {
        'sales_a': '#636EFA',   # 판매금액 A (A 대표색)
        'sales_b': '#EF553B',   # 판매금액 B (B 대표색)
        'views_a': '#AB63FA',   # 조회건수 A
        'views_b': '#FFA15A',   # 조회건수 B
        'counts_a': '#19D3F3',  # 판매건수 A
        'counts_b': '#FF6692'   # 판매건수 B
    }
}

# =====================================================================================
# 데이터 사전 처리 함수
# =====================================================================================
def add_daily_growth_rates(df):
    """일별 데이터에 '판매금액', '조회건수', '판매건수'의 전주 대비 증가율을 계산하여 추가합니다."""
    if df.empty: return df
    df_sorted = df.sort_values('날짜').copy().set_index('날짜')
    full_range = pd.date_range(start=df_sorted.index.min(), end=df_sorted.index.max(), freq='D')
    df_full = df_sorted.reindex(full_range)
    metrics = ['판매금액', '조회건수', '판매건수']
    for metric in metrics:
        prev_week = df_full[metric].shift(7)
        prev_2_weeks = df_full[metric].shift(14)
        baseline = prev_week.where(prev_week.notna() & (prev_week != 0), prev_2_weeks)
        growth = (df_full[metric] - baseline) / baseline * 100
        df_full[f'{metric}_증가율'] = growth.round(1)
    return df_full.loc[df_sorted.index].reset_index()

def add_client_daily_growth_rates(df):
    """거래처별 일일 매출 데이터에 전주 대비 성장률을 계산하여 추가합니다."""
    if df.empty: return df
    client_cols = [col for col in df.columns if col.startswith("C_")]
    if not client_cols: return df
    df_clients_long = df[['날짜'] + client_cols].melt(id_vars='날짜', value_vars=client_cols, var_name='업체', value_name='매출')
    all_dates = pd.date_range(start=df_clients_long['날짜'].min(), end=df_clients_long['날짜'].max(), freq='D')
    all_clients = df_clients_long['업체'].unique()
    multi_index = pd.MultiIndex.from_product([all_dates, all_clients], names=['날짜', '업체'])
    df_clients_full = df_clients_long.set_index(['날짜', '업체']).reindex(multi_index).reset_index()
    df_clients_full.sort_values(['업체', '날짜'], inplace=True)
    df_clients_full['전주매출'] = df_clients_full.groupby('업체')['매출'].shift(7)
    df_clients_full['전전주매출'] = df_clients_full.groupby('업체')['매출'].shift(14)
    baseline = df_clients_full['전주매출'].where(df_clients_full['전주매출'].notna() & (df_clients_full['전주매출'] != 0), df_clients_full['전전주매출'])
    current_sales = df_clients_full['매출']
    growth = np.where(baseline.notna() & (baseline != 0), ((current_sales - baseline) / baseline) * 100, 0)
    growth = np.where((baseline == 0) & (current_sales == 0), 0, growth)
    df_clients_full['전주대비_성장률'] = pd.Series(growth, index=df_clients_full.index).round(1)
    df_growth_wide = df_clients_full.pivot(index='날짜', columns='업체', values='전주대비_성장률')
    df_growth_wide.columns = [f"G_{col.replace('C_', '')}" for col in df_growth_wide.columns]
    return pd.merge(df, df_growth_wide, on='날짜', how='left')

def create_weekly_summary_df(df):
    """일별 데이터를 주별(월-금) 데이터로 요약하고, 주차별 증가율을 계산합니다."""
    if df.empty or '날짜' not in df.columns: return pd.DataFrame()
    dff_weekdays = df[df['날짜'].dt.dayofweek < 5].copy()
    if dff_weekdays.empty: return pd.DataFrame()
    dff_weekdays['주별_시작일'] = dff_weekdays['날짜'] - pd.to_timedelta(dff_weekdays['날짜'].dt.dayofweek, unit='d')
    df_weekly = dff_weekdays.groupby('주별_시작일').sum(numeric_only=True).reset_index().rename(columns={'주별_시작일': '날짜'})
    df_weekly = df_weekly[df_weekly['판매금액'] > 0].copy()
    for metric in ['판매금액', '조회건수', '판매건수']:
        df_weekly[f'{metric}_증가율'] = (df_weekly[metric].pct_change() * 100).round(1)
    return df_weekly

# =====================================================================================
# Dash 대시보드 생성 및 실행
# =====================================================================================
def get_week_label(monday_date):
    """주어진 날짜(월요일)를 바탕으로 'YYYY년 M월 N주차' 형식의 레이블을 생성합니다."""
    year, month = monday_date.year, monday_date.month
    first_day_of_month = pd.Timestamp(year=year, month=month, day=1)
    anchor_monday = first_day_of_month - pd.to_timedelta(first_day_of_month.dayofweek, unit='d')
    if first_day_of_month.dayofweek == 6:
        anchor_monday += pd.to_timedelta(7, unit='d')
    days_since_anchor = (monday_date - anchor_monday).days
    week_number = (days_since_anchor // 7) + 1
    return f"{year}년 {month}월 {week_number}주차"

def run_dash_dashboard(df_daily, df_weekly):
    """데이터프레임을 입력받아 Dash 대시보드를 실행하는 메인 함수 - 최종 수정본"""
    brand_cols = [col for col in df_daily.columns if col.startswith("B_")]
    client_cols = [col for col in df_daily.columns if col.startswith("C_")]

    app = Dash(__name__, suppress_callback_exceptions=True)
    server = app.server

    @server.route("/shutdown", methods=["POST"])
    def shutdown():
        os.kill(os.getpid(), signal.SIGINT)
        return "Shutting down..."

    app.index_string = '''
    <!DOCTYPE html>
    <html>
        <head>
            {%metas%}
            <title>웹로그 대시보드</title>
            {%favicon%}
            {%css%}
            <style>
                body {
                    font-family: 'Malgun Gothic', Arial, sans-serif;
                    margin: 0;
                    padding: 0;
                }
                .chart-container { width: 100% !important; height: auto !important; min-height: 300px; }
                .plotly-graph-div, .svg-container { width: 100% !important; height: 100% !important; }
                .dashboard-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 15px; padding: 15px; }
                .dashboard-row { display: contents; }
                @media print {
                    @page { size: A4 landscape; margin: 0.2in; }
                    body { width: 100% !important; margin: 0; padding: 0; }
                    .dashboard-grid { display: grid !important; grid-template-columns: 1fr 1fr !important; gap: 10px !important; width: 100% !important; max-width: none !important; }
                    .chart-container { width: 100% !important; height: 280px !important; page-break-inside: avoid; }
                    .plotly-graph-div, .svg-container { width: 100% !important; height: 100% !important; }
                }
                @media screen and (max-width: 1200px) { .dashboard-grid { grid-template-columns: 1fr; gap: 15px; } }
                @media screen and (max-width: 768px) {
                    .summary-cards { flex-direction: column; align-items: center; }
                    .summary-card { width: 90% !important; margin: 5px 0 !important; }
                    .chart-container { min-height: 300px; }
                }
            </style>
            <script>
                window.addEventListener("beforeunload", function() { navigator.sendBeacon("http://127.0.0.1:8052/shutdown"); });
                function optimizeForPrint() { const charts = document.querySelectorAll('.plotly-graph-div'); charts.forEach(chart => { if (window.Plotly) { window.Plotly.Plots.resize(chart); } }); }
                window.addEventListener('beforeprint', optimizeForPrint);
                window.addEventListener('resize', function() { const charts = document.querySelectorAll('.plotly-graph-div'); charts.forEach(chart => { if (window.Plotly) { window.Plotly.Plots.resize(chart); } }); });
            </script>
        </head>
        <body> {%app_entry%} <footer> {%config%} {%scripts%} {%renderer%} </footer> </body>
    </html>
    '''

    holidays_for_plotly = []
    if not df_daily.empty:
        start_year, end_year = df_daily['날짜'].min().year, df_daily['날짜'].max().year
        kr_holidays_list = [h for year in range(start_year, end_year + 1) for h in holidays.KR(years=year).keys()]
        holidays_for_plotly = [dict(bounds=[str(d), str(d + timedelta(days=1))]) for d in kr_holidays_list]

    start_date_default = df_daily['날짜'].min().date()
    previous_dates = df_daily[df_daily['날짜'].dt.date < date.today()]['날짜'].dt.date
    end_date_default = previous_dates.max() if not previous_dates.empty else df_daily['날짜'].max().date()
    yesterday_default = end_date_default
    
    dashboard_tab_layout = html.Div([
        html.Div([
            html.Button('전일', id='btn-yesterday', n_clicks=0),
            html.Button('주간', id='btn-this-week', n_clicks=0),
            html.Button('전주', id='btn-last-week', n_clicks=0),
            html.Button('당월', id='btn-this-month', n_clicks=0),
            html.Button('전월', id='btn-last-month', n_clicks=0),
            html.Button('🖨️ 인쇄용 보기', id='btn-print', n_clicks=0,
                      style={'backgroundColor': '#28a745', 'color': 'white', 'marginLeft': '20px'})
        ], className='control-buttons',
          style={"display": "flex", "gap": "10px", "margin": "10px 20px 5px 20px", "justify-content": "center", "flex-wrap": "wrap"}),

        html.Div([
            dcc.DatePickerRange(id="date-picker",
                                min_date_allowed=df_daily['날짜'].min().date(), max_date_allowed=date.today(),
                                start_date=start_date_default, end_date=end_date_default, display_format='YYYY-MM-DD'),
            dcc.Dropdown(id="client-dropdown",
                       options=[{"label": c.replace("C_", ""), "value": c} for c in client_cols],
                       value=client_cols[:5], multi=True, placeholder="거래처 선택",
                       style={'width': '100%', 'maxWidth': '600px'}),
        ], className='date-picker-container',
          style={"display": "flex", "gap": "20px", "margin": "5px 20px 10px 20px", "justify-content": "center", "align-items": "center", "flex-wrap": "wrap"}),

        html.Div(id='summary-table', className='summary-section', style={'margin': '0 auto 5px auto', 'width': '98%', 'padding': '5px'}),
        html.Div([
            html.Div([dcc.Graph(id="daily-chart", className='chart-container')], className='chart-item no-break'),
            html.Div([dcc.Graph(id="weekly-chart", className='chart-container')], className='chart-item no-break'),
            html.Div([dcc.Graph(id="brand-chart", className='chart-container')], className='chart-item no-break'),
            html.Div([dcc.Graph(id="client-chart", className='chart-container')], className='chart-item no-break'),
        ], className='dashboard-grid print-friendly')
    ])

    comparison_tab_layout = html.Div([
        html.Div([
            html.Div([
                html.Label("비교 모드:", style={'fontWeight': 'bold', 'marginRight': '10px'}),
                dcc.RadioItems(
                    id='comparison-mode-radio',
                    options=[{'label': '일자 비교', 'value': 'daily'}, {'label': '기간 비교', 'value': 'periodic'}],
                    value='daily', labelStyle={'display': 'inline-block', 'margin-left': '10px'}
                ),
            ], style={'display': 'flex', 'alignItems': 'center'}),
            
            html.Div(id='date-pickers-daily', children=[
                html.Label("기준일(A):", style={'fontWeight': 'bold', 'marginRight': '5px'}),
                dcc.DatePickerSingle(id='compare-date-a', date=yesterday_default, display_format='YYYY-MM-DD'),
                html.Label("비교일(B):", style={'fontWeight': 'bold', 'marginLeft': '15px', 'marginRight': '5px'}),
                dcc.DatePickerSingle(id='compare-date-b', date=yesterday_default - timedelta(days=7), display_format='YYYY-MM-DD')
            ], style={'display': 'flex', 'alignItems': 'center'}),

            html.Div(id='date-pickers-periodic', children=[
                html.Label("기간(A):", style={'fontWeight': 'bold', 'marginRight': '5px'}),
                dcc.DatePickerRange(id='compare-period-a', start_date=end_date_default - timedelta(days=6), end_date=end_date_default, display_format='YYYY-MM-DD'),
                html.Label("기간(B):", style={'fontWeight': 'bold', 'marginLeft': '15px', 'marginRight': '5px'}),
                dcc.DatePickerRange(id='compare-period-b', start_date=end_date_default - timedelta(days=13), end_date=end_date_default - timedelta(days=7), display_format='YYYY-MM-DD')
            ], style={'display': 'none', 'alignItems': 'center'}),
            
            html.Button('분석 실행', id='run-comparison-btn', n_clicks=0, 
                        style={'marginLeft': '20px', 'padding': '8px 16px', 'fontSize': '15px', 'fontWeight': 'bold'}),

        ], style={'display': 'flex', 'justifyContent': 'center', 'alignItems': 'center', 'gap': '20px', 'margin': '20px 0'}),
        
        html.Div(id='comparison-output', style={'margin': '20px'})
    ])

    app.layout = html.Div([
        html.Div([
            html.Img(src=f'data:image/png;base64,{base64.b64encode(open(LOGO_FILE, "rb").read()).decode()}' if os.path.exists(LOGO_FILE) else "",
                    style={'height':'100px', 'width':'auto', 'margin':'10px'}),
            html.H1("📊 웹로그 대시보드",
                   style={"textAlign": "center", 'flex-grow': '1', 'font-weight': 'bold', 'fontSize': '40px', 'margin': '0'})
        ], className='header',
          style={'display': 'flex', 'align-items': 'center', 'background-color': '#f8f9fa',
                 'border-bottom': '1px solid #dee2e6', 'padding': '10px 20px'}),

        dcc.Tabs(id="tabs-main", value='tab-dashboard', className='dash-tabs', children=[
            dcc.Tab(label='📈 종합 대시보드', value='tab-dashboard'),
            dcc.Tab(label='🔍 기간/일자 비교', value='tab-comparison'),
        ]),

        html.Div([
            html.Div(id='tab-content-dashboard', children=dashboard_tab_layout),
            html.Div(id='tab-content-comparison', children=comparison_tab_layout, style={'display': 'none'}),
        ])
    ])

    # --- [수정] create_responsive_figure 함수에서 margin 설정 제거 ---
    def create_responsive_figure(fig, chart_type="default"):
        fig.update_layout(
            autosize=True, font=dict(size=11),
            legend=dict(orientation="h", yanchor="bottom", y=-0.3, xanchor="center", x=0.5, font=dict(size=10))
        )
        if chart_type == "pie":
            fig.update_traces(textfont_size=11, textposition="inside")
        return fig
    
    @app.callback(
        Output('tab-content-dashboard', 'style'),
        Output('tab-content-comparison', 'style'),
        Input('tabs-main', 'value')
    )
    def display_tab(tab_value):
        if tab_value == 'tab-dashboard':
            return {'display': 'block'}, {'display': 'none'}
        elif tab_value == 'tab-comparison':
            return {'display': 'none'}, {'display': 'block'}
        return {'display': 'block'}, {'display': 'none'}

    @app.callback(
        Output('date-picker', 'start_date'), Output('date-picker', 'end_date'),
        [Input(b_id, 'n_clicks') for b_id in ['btn-yesterday', 'btn-this-week', 'btn-last-week', 'btn-this-month', 'btn-last-month']],
        prevent_initial_call=True
    )
    def update_date_range_from_buttons_original(*args):
        today = date.today()
        triggered_id = dash.ctx.triggered_id
        start_date, end_date = None, None
        if triggered_id == 'btn-yesterday':
            previous_dates = df_daily[df_daily['날짜'].dt.date < today]['날짜'].dt.date
            if not previous_dates.empty:
                start_date, end_date = previous_dates.max(), previous_dates.max()
        elif triggered_id == 'btn-this-week':
            start_date, end_date = today - timedelta(days=today.weekday()), today
        elif triggered_id == 'btn-last-week':
            end_date = today - timedelta(days=today.weekday() + 1)
            start_date = end_date - timedelta(days=6)
        elif triggered_id == 'btn-this-month':
            start_date, end_date = today.replace(day=1), today
        elif triggered_id == 'btn-last-month':
            end_date = today.replace(day=1) - timedelta(days=1)
            start_date = end_date.replace(day=1)
        return start_date, end_date

    app.clientside_callback("function(n_clicks) { if (n_clicks > 0) { setTimeout(() => { window.print(); }, 100); } return ''; }",
        Output('btn-print', 'title'), Input('btn-print', 'n_clicks'))

    @app.callback(
        [Output("daily-chart", "figure"), Output("weekly-chart", "figure"),
         Output("brand-chart", "figure"), Output("client-chart", "figure"),
         Output("summary-table", "children")],
        [Input("date-picker", "start_date"), Input("date-picker", "end_date"), Input("client-dropdown", "value")]
    )
    def update_charts_original(start_date, end_date, selected_clients):
        if not start_date or not end_date: return [go.Figure()]*4 + [[]]
        mask = (df_daily['날짜'].dt.date >= pd.to_datetime(start_date).date()) & (df_daily['날짜'].dt.date <= pd.to_datetime(end_date).date())
        dff_filtered = df_daily.loc[mask].copy()
        start_dt, end_dt = pd.to_datetime(start_date), pd.to_datetime(end_date)
        duration_days = (end_dt - start_dt).days + 1
        tick_count = duration_days if duration_days <= 8 else (10 if duration_days <= 31 else 15)
        if dff_filtered.empty:
            empty_fig = go.Figure().add_annotation(text="선택한 기간에 데이터가 없습니다", x=0.5, y=0.5, showarrow=False, font=dict(size=16))
            return empty_fig, empty_fig, empty_fig, empty_fig, []
        summary_df = dff_filtered.copy()
        summary_df['요일'] = summary_df['날짜'].dt.day_name(locale='ko_KR')
        summary_df = summary_df.groupby('요일')[['조회건수', '판매건수', '판매금액']].mean().reindex(['월요일', '화요일', '수요일', '목요일', '금요일']).dropna()
        cards = [html.Div([
            html.H5(day, style={'margin': '0 0 8px 0', 'color': '#333'}), html.Hr(style={'margin': '8px 0'}),
            html.P(f"👀 {data['조회건수']:,.0f} 건", style={'fontSize': 14, 'margin': '10px 0'}),
            html.P(f"🛒 {data['판매건수']:,.0f} 건", style={'fontSize': 14, 'margin': '10px 0'}),
            html.P(f"💰 {data['판매금액']:,.0f} 원", style={'fontSize': 14, 'margin': '10px 0', 'fontWeight': 'bold', 'color': '#007bff'})
        ], className='summary-card', style={'border': '1px solid #ddd', 'borderRadius': '8px', 'padding': '10px', 'textAlign': 'center', 'width': '18%', 'boxShadow': '2px 2px 5px lightgrey', 'backgroundColor': 'white'}) for day, data in summary_df.iterrows()]
        summary_table_html = html.Div([html.H4("📅 요일별 평균", style={'textAlign': 'center', 'marginBottom': '15px'}),
                                      html.Div(cards, className='summary-cards', style={'display': 'flex', 'justifyContent': 'space-around', 'gap': '10px', 'flexWrap': 'wrap'})]) if cards else []
        title_style = {'y':0.95, 'x':0.5, 'xanchor': 'center', 'yanchor': 'top', 'font': {'size': 18, 'weight': 'bold'}}
        legend_style = dict(orientation="h", yanchor="top", y=-0.3, xanchor="center", x=0.5)
        date_breaks = [dict(bounds=["sat", "mon"])] + holidays_for_plotly
        if duration_days < 2:
            fig1 = make_subplots(specs=[[{"secondary_y": True}]])
            dff_filtered['판매금액_억'] = dff_filtered['판매금액'] / 100_000_000
            fig1.add_trace(go.Bar(x=dff_filtered['날짜'].dt.strftime('%Y-%m-%d'), y=dff_filtered['판매금액'], name="판매금액", marker_color="#F18F01"), secondary_y=False)
            growth_series = dff_filtered['판매금액_증가율'].copy(); growth_series[~np.isfinite(growth_series)] = np.nan; growth_series[growth_series == 0] = np.nan
            daily_growth_text = growth_series.map('{:.1f}%'.format, na_action='ignore').fillna('')
            fig1.add_trace(go.Scatter(x=dff_filtered['날짜'].dt.strftime('%Y-%m-%d'), y=dff_filtered['판매금액'], mode='text', text=daily_growth_text, textposition='top center',
                                     textfont=dict(size=11, color="#F18F01", weight='bold'), showlegend=False, hoverinfo='none'), secondary_y=False)
            fig1.update_layout(title={**title_style, 'text': "📊 일별 주요 지표 추이"}, legend=legend_style)
            fig1.update_yaxes(title_text="금액 (억)", secondary_y=False, tickformat=".2s"); fig1.update_yaxes(title_text="건수", secondary_y=True, showgrid=False)
        else:
            fig1 = make_subplots(specs=[[{"secondary_y": True}]])
            fig1.add_trace(go.Scatter(x=dff_filtered['날짜'], y=dff_filtered['판매금액'], mode='lines', line=dict(color='rgba(0,0,0,0)'), showlegend=False, hovertemplate='<b>%{x|%Y-%m-%d}</b><extra></extra>'), secondary_y=False)
            dff_filtered['판매금액_억'] = dff_filtered['판매금액'] / 100_000_000
            hovertemplate_daily = '<b>%{fullData.name}</b><br>%{y:,}건<br>전주 대비: %{customdata[0]:.1f}%<extra></extra>'
            hovertemplate_bar = '<b>%{fullData.name}</b><br>%{customdata[0]:.2f}억<br>전주 대비: %{customdata[1]:.1f}%<extra></extra>'
            fig1.add_trace(go.Scatter(x=dff_filtered['날짜'], y=dff_filtered['조회건수'], name="조회건수", mode="lines+markers", line=dict(color=CHART_COLORS['main_daily']['조회건수']), customdata=dff_filtered[['조회건수_증가율']].fillna(0), hovertemplate=hovertemplate_daily), secondary_y=True)
            fig1.add_trace(go.Scatter(x=dff_filtered['날짜'], y=dff_filtered['판매건수'], name="판매건수", mode="lines+markers", line=dict(color=CHART_COLORS['main_daily']['판매건수']), customdata=dff_filtered[['판매건수_증가율']].fillna(0), hovertemplate=hovertemplate_daily), secondary_y=True)
            fig1.add_trace(go.Bar(x=dff_filtered['날짜'], y=dff_filtered['판매금액'], name="판매금액", marker_color=CHART_COLORS['main_daily']['판매금액'], customdata=dff_filtered[['판매금액_억', '판매금액_증가율']].fillna(0), hovertemplate=hovertemplate_bar), secondary_y=False)
            growth_series = dff_filtered['판매금액_증가율'].copy(); growth_series[~np.isfinite(growth_series)] = np.nan; growth_series[growth_series == 0] = np.nan
            daily_growth_text = growth_series.map('{:.1f}%'.format, na_action='ignore').fillna('')
            fig1.add_trace(go.Scatter(x=dff_filtered['날짜'], y=dff_filtered['판매금액'], mode='text', text=daily_growth_text, textposition='top center', textfont=dict(size=11, color=CHART_COLORS['main_daily']['증가율텍스트'], weight='bold'), showlegend=False, hoverinfo='none'), secondary_y=False)
            fig1.update_layout(title={**title_style, 'text': "📊 일별 주요 지표 추이"}, hovermode="x unified", legend=legend_style)
            fig1.update_yaxes(title_text="금액 (억)", secondary_y=False, tickformat=".2s"); fig1.update_yaxes(title_text="건수", secondary_y=True)
            padded_range = [dff_filtered['날짜'].min() - timedelta(days=0.5), dff_filtered['날짜'].max() + timedelta(days=0.5)]
            fig1.update_xaxes(rangebreaks=date_breaks, tickformat='%b %d', nticks=tick_count, range=padded_range)
        weekly_mask = (df_weekly['날짜'] >= (start_dt - timedelta(days=start_dt.weekday()))) & (df_weekly['날짜'] <= end_dt)
        dff_weekly_filtered = df_weekly.loc[weekly_mask].copy()
        if dff_weekly_filtered.empty or duration_days < 8:
            fig2 = go.Figure().add_annotation(text="주별 비교는 8일 이상을 선택해주세요", x=0.5, y=0.5, showarrow=False, font=dict(size=16))
            fig2.update_layout(title={**title_style, 'text': "📈 주별 주요 지표 추이"}, xaxis_visible=False, yaxis_visible=False)
        else:
            dff_weekly_filtered['판매금액_억'] = dff_weekly_filtered['판매금액'] / 100_000_000; dff_weekly_filtered['주차정보'] = dff_weekly_filtered['날짜'].apply(get_week_label)
            fig2 = make_subplots(specs=[[{"secondary_y": True}]])
            fig2.add_trace(go.Scatter(x=dff_weekly_filtered['날짜'], y=dff_weekly_filtered['판매금액'], mode='lines', line=dict(color='rgba(0,0,0,0)'), customdata=dff_weekly_filtered['주차정보'], hovertemplate='<b>%{customdata}</b><extra></extra>', showlegend=False), secondary_y=False)
            hovertemplate_w_daily = '<b>%{fullData.name}</b><br>%{y:,}건<br>전주 대비: %{customdata[0]:.1f}%<extra></extra>'
            hovertemplate_w_bar = '<b>%{fullData.name}</b><br>%{customdata[0]:.2f}억<br>전주 대비: %{customdata[1]:.1f}%<extra></extra>'
            fig2.add_trace(go.Scatter(x=dff_weekly_filtered['날짜'], y=dff_weekly_filtered['조회건수'], name="주별 조회건수", mode="lines+markers", customdata=dff_weekly_filtered[['조회건수_증가율']].fillna(0), hovertemplate=hovertemplate_w_daily), secondary_y=True)
            fig2.add_trace(go.Scatter(x=dff_weekly_filtered['날짜'], y=dff_weekly_filtered['판매건수'], name="주별 판매건수", mode="lines+markers", customdata=dff_weekly_filtered[['판매건수_증가율']].fillna(0), hovertemplate=hovertemplate_w_daily), secondary_y=True)
            fig2.add_trace(go.Bar(x=dff_weekly_filtered['날짜'], y=dff_weekly_filtered['판매금액'], name="주별 판매금액", marker_color=CHART_COLORS['main_weekly']['판매금액'], customdata=dff_weekly_filtered[['판매금액_억', '판매금액_증가율']].fillna(0), hovertemplate=hovertemplate_w_bar), secondary_y=False)
            growth_series_weekly = dff_weekly_filtered['판매금액_증가율'].copy(); growth_series_weekly[~np.isfinite(growth_series_weekly)] = np.nan; growth_series_weekly[growth_series_weekly == 0] = np.nan
            weekly_growth_text = growth_series_weekly.map('{:.1f}%'.format, na_action='ignore').fillna('')
            fig2.add_trace(go.Scatter(x=dff_weekly_filtered['날짜'], y=dff_weekly_filtered['판매금액'], mode='text', text=weekly_growth_text, textposition='top center', textfont=dict(size=11, color=CHART_COLORS['main_weekly']['판매금액'], weight='bold'), showlegend=False, hoverinfo='none'), secondary_y=False)
            fig2.update_layout(title={**title_style, 'text': "📈 주별 주요 지표 추이"}, hovermode="x unified", legend=legend_style)
            fig2.update_yaxes(title_text="금액 (억)", secondary_y=False, tickformat=".2s"); fig2.update_yaxes(title_text="건수", secondary_y=True, showgrid=False)
            fig2.update_xaxes(tickvals=dff_weekly_filtered['날짜'], ticktext=[d.strftime('%b %d') for d in dff_weekly_filtered['날짜']])
        brand_data = dff_filtered[brand_cols].sum(); brand_data.index = [b.replace("B_", "") for b in brand_data.index]
        fig3 = px.pie(names=brand_data.index, values=brand_data.values, hole=0.3)
        fig3.update_layout(title={**title_style, 'text': "🚗 브랜드별 매출 비중"}, legend=legend_style,height=500)
        fig3.update_traces(textposition="inside", texttemplate='%{label}<br>%{percent:.1%}', textfont_size=14, insidetextfont=dict(weight='bold', color='white'))
        if not selected_clients:
            fig4 = go.Figure().add_annotation(text="거래처를 선택해주세요", x=0.5, y=0.5, showarrow=False, font=dict(size=20))
            fig4.update_layout(title={**title_style, 'text': "🏆 주요 거래처 매출 추이"})
        else:
            unit_label, suffix = '매출 (천만원)', '천만원'
            if duration_days < 2:
                dff_clients_long = dff_filtered.melt(id_vars='날짜', value_vars=selected_clients, var_name='업체', value_name='매출')
                dff_clients_long['업체'] = dff_clients_long['업체'].str.replace('C_', ''); dff_clients_long['매출'] /= 10_000_000
                fig4 = px.bar(dff_clients_long, x='업체', y='매출', color='업체', text='매출', labels={'매출': unit_label, '업체': '거래처'})
                max_y_val = dff_clients_long['매출'].max() if not dff_clients_long.empty else 1
                fig4.update_yaxes(range=[0, max_y_val * 1.3])
                fig4.update_traces(texttemplate='%{y:.1f}', textposition='outside', textfont=dict(weight='bold'), hovertemplate='매출: %{y:,.1f}천만원<extra></extra>')
            else:
                fig4 = go.Figure()
                dff_clients_filtered = dff_filtered[['날짜'] + selected_clients + [f"G_{c.replace('C_', '')}" for c in selected_clients if f"G_{c.replace('C_', '')}" in df_daily.columns]]
                if not dff_clients_filtered.empty:
                    fig4.add_trace(go.Scatter(x=dff_clients_filtered['날짜'], y=[None] * len(dff_clients_filtered), mode='lines', line=dict(color='rgba(0,0,0,0)'), showlegend=False, hovertemplate='<b>%{x|%Y-%m-%d}</b><extra></extra>'))
                for client in selected_clients:
                    growth_col = f"G_{client.replace('C_', '')}"; client_name = client.replace("C_", "")
                    dff_client = dff_clients_filtered[['날짜', client, growth_col] if growth_col in dff_clients_filtered else ['날짜', client]].copy()
                    dff_client.rename(columns={client: '매출', growth_col: '전주대비_성장률'}, inplace=True); dff_client['매출'] /= 10_000_000
                    custom_data = dff_client[['전주대비_성장률']].fillna(0) if '전주대비_성장률' in dff_client else pd.DataFrame({'전주대비_성장률': [0]*len(dff_client)})
                    fig4.add_trace(go.Scatter(x=dff_client['날짜'], y=dff_client['매출'], name=client_name, mode='lines+markers', customdata=custom_data,
                                             hovertemplate='<b>%{fullData.name}</b><br>매출: %{y:,.1f}천만원<br>전주 대비: %{customdata[0]:.1f}%<extra></extra>',
                                             line=dict(width=3), marker=dict(size=8)))
                fig4.update_xaxes(rangebreaks=date_breaks, tickformat='%b %d', nticks=tick_count)
            fig4.update_layout(title={**title_style, 'text': "🏆 주요 거래처 매출 추이"}, legend=legend_style, legend_title_text='<b>업체</b>', hovermode="x unified")
            fig4.update_yaxes(ticksuffix=suffix)
        fig1 = create_responsive_figure(fig1, "line"); fig2 = create_responsive_figure(fig2, "line"); fig3 = create_responsive_figure(fig3, "pie"); fig4 = create_responsive_figure(fig4, "line")
        return fig1, fig2, fig3, fig4, summary_table_html

    @app.callback(Output('date-pickers-daily', 'style'), Output('date-pickers-periodic', 'style'), Input('comparison-mode-radio', 'value'))
    def switch_comparison_mode(selected_mode):
        if selected_mode == 'daily':
            return {'display': 'flex', 'alignItems': 'center'}, {'display': 'none'}
        else:
            return {'display': 'none'}, {'display': 'flex', 'alignItems': 'center'}

    @app.callback(
    Output('comparison-output', 'children'),
    Input('run-comparison-btn', 'n_clicks'),
    [State('comparison-mode-radio', 'value'),
     State('compare-date-a', 'date'), State('compare-date-b', 'date'),
     State('compare-period-a', 'start_date'), State('compare-period-a', 'end_date'),
     State('compare-period-b', 'start_date'), State('compare-period-b', 'end_date')]
    )
    def run_comparison_analysis(n_clicks, mode, date_a, date_b, p_start_a, p_end_a, p_start_b, p_end_b):
        if n_clicks == 0:
            return html.P("비교할 조건을 선택하고 '분석 실행' 버튼을 클릭하세요.", style={'textAlign': 'center'})
        
        df_a, df_b = None, None

        if mode == 'daily':
            df_a = df_daily[df_daily['날짜'].dt.date == pd.to_datetime(date_a).date()]
            df_b = df_daily[df_daily['날짜'].dt.date == pd.to_datetime(date_b).date()]
        elif mode == 'periodic':
            mask_a = (df_daily['날짜'].dt.date >= pd.to_datetime(p_start_a).date()) & (df_daily['날짜'].dt.date <= pd.to_datetime(p_end_a).date())
            df_a = df_daily.loc[mask_a].copy()
            mask_b = (df_daily['날짜'].dt.date >= pd.to_datetime(p_start_b).date()) & (df_daily['날짜'].dt.date <= pd.to_datetime(p_end_b).date())
            df_b = df_daily.loc[mask_b].copy()

        if df_a.empty or df_b.empty:
            return html.P("선택한 날짜/기간에 데이터가 없습니다.", style={'textAlign': 'center', 'color': 'red'})

        if mode == 'daily':
            # 1-1. KPI 카드 생성
            card_style = {'border': '1px solid #ddd', 'borderRadius': '8px', 'padding': '15px', 'textAlign': 'center', 'flex': '1', 'boxShadow': '2px 2px 5px lightgrey', 'backgroundColor': 'white', 'min-width': '150px'}
            kpi_cards = []
            metric_order = ['조회건수', '판매건수', '판매금액']
            units = {'판매금액': '원', '조회건수': '건', '판매건수': '건'}; emojis = {'판매금액': '💰', '조회건수': '👀', '판매건수': '🛒'}
            for metric in metric_order:
                val_a = df_a[metric].sum(); val_b = df_b[metric].sum()
                delta = ((val_a - val_b) / val_b * 100) if val_b != 0 else (100 if val_a > 0 else 0)
                delta_color = '#d9534f' if delta < 0 else '#5cb85c'
                kpi_cards.append(html.Div([
                    html.H5(metric, style={'fontSize': '18px'}), html.Hr(),
                    html.P(f"{emojis[metric]} A : {val_a:,.0f} {units[metric]}", style={'fontSize':18, 'fontWeight':'500', 'margin': '8px 0'}),
                    html.P(f"{emojis[metric]} B : {val_b:,.0f} {units[metric]}", style={'fontSize':18, 'fontWeight':'500', 'margin': '8px 0'}),
                    html.Hr(), html.H6(f"{delta:+.1f}%", style={'color': delta_color, 'fontWeight': 'bold', 'fontSize': 22})
                ], style=card_style))
            
            col_a, col_b = f'{date_a} (A)', f'{date_b} (B)'
            color_map = { col_a: CHART_COLORS['comparison']['period_a'], col_b: CHART_COLORS['comparison']['period_b'] }
            
            # 1-2. 브랜드별 매출 비중 파이 차트 생성
            fig_brand_pie = make_subplots(rows=1, cols=2, specs=[[{'type':'domain'}, {'type':'domain'}]], subplot_titles=('A', 'B'))
            brand_a_pie = df_a[brand_cols].sum(); brand_a_pie.index = [b.replace("B_", "") for b in brand_a_pie.index]
            brand_b_pie = df_b[brand_cols].sum(); brand_b_pie.index = [b.replace("B_", "") for b in brand_b_pie.index]
            fig_brand_pie.add_trace(go.Pie(labels=brand_a_pie.index, values=brand_a_pie.values, name="A"), 1, 1)
            fig_brand_pie.add_trace(go.Pie(labels=brand_b_pie.index, values=brand_b_pie.values, name="B"), 1, 2)
            fig_brand_pie.update_traces(hole=.4, hoverinfo="label+percent+name", textinfo='percent+label', textfont_size=12, insidetextfont=dict(weight='bold'))
            fig_brand_pie.update_layout(
                title={'text': "<b>🚗 브랜드별 매출 비중</b>", 'font': {'size': 22}, 'x': 0.5},
                margin=dict(t=80, b=40, l=20, r=20),
                showlegend=False
            )

            # 1-3. 브랜드별 매출 금액 막대 차트 생성
            brand_a = df_a[brand_cols].T.iloc[:,0]; brand_a.index = [c.replace('B_', '') for c in brand_a.index]
            brand_b = df_b[brand_cols].T.iloc[:,0]; brand_b.index = [c.replace('B_', '') for c in brand_b.index]
            df_brand_comp = pd.DataFrame({col_a: brand_a, col_b: brand_b})
            df_brand_comp['diff_pct'] = ((df_brand_comp[col_a] - df_brand_comp[col_b]) / df_brand_comp[col_b] * 100).replace([np.inf, -np.inf], np.nan)
            df_brand_comp['diff'] = df_brand_comp[col_a] - df_brand_comp[col_b]
            
            df_brand_long = pd.melt(df_brand_comp.reset_index(), id_vars=['index', 'diff_pct', 'diff'], value_vars=[col_a, col_b], var_name='날짜', value_name='매출')
            df_brand_long = pd.merge(df_brand_long, df_brand_comp[[col_a, col_b]], left_on='index', right_index=True)
            
            fig_brand = px.bar(df_brand_long, x='index', y='매출', color='날짜', barmode='group', 
                            custom_data=[col_a, col_b, 'diff'], color_discrete_map=color_map)
            
            hovertemplate = ("<b>%{x}</b><br><br>" + "A 매출: %{customdata[0]:,.0f}원<br>" + "B 매출: %{customdata[1]:,.0f}원<br>" + "A-B 금액: %{customdata[2]:,.0f}원" + "<extra></extra>")
            fig_brand.data[0].hovertemplate = hovertemplate
            fig_brand.data[1].hovertemplate = '<extra></extra>'

            valid_pcts = df_brand_comp['diff_pct'].dropna()
            max_growth_pct = valid_pcts.max() if not valid_pcts.empty else None
            min_growth_pct = valid_pcts.min() if not valid_pcts.empty else None
            text_labels = df_brand_comp['diff_pct'].map('{:+.1f}%'.format, na_action='ignore').fillna('')
            text_colors = ['red' if x == max_growth_pct else ('blue' if x == min_growth_pct else 'black') for x in df_brand_comp['diff_pct']]
            fig_brand.add_trace(go.Scatter(
                x=df_brand_comp.index, y=df_brand_comp[[col_a, col_b]].max(axis=1), text=text_labels, mode='text',
                textposition='top center', textfont=dict(color=text_colors, size=12, weight='bold'), showlegend=False, hoverinfo='none'
            ))
            fig_brand.update_layout(
                title={
                    'text': "<b>🚗 브랜드별 매출 비교</b>",
                    'y':0.97, 'x':0.5, 'xanchor': 'center', 'yanchor': 'top',
                    'font': {'size': 20, 'weight': 'bold'}
                },
                yaxis_title="판매금액(원)", margin=dict(l=40, r=20, t=100, b=80),
                showlegend=False, hovermode='x unified'
            )
            fig_brand.update_xaxes(title_text=None)

            # 1-4. 주요 거래처 매출 비교 막대 차트 생성
            top_clients_a = df_a[client_cols].T.iloc[:,0].nlargest(10).index; top_clients_b = df_b[client_cols].T.iloc[:,0].nlargest(10).index
            top_clients = list(dict.fromkeys(list(top_clients_a) + list(top_clients_b)))
            client_a = df_a[top_clients].T.iloc[:,0]; client_a.index = [c.replace('C_', '') for c in client_a.index]
            client_b = df_b[top_clients].T.iloc[:,0]; client_b.index = [c.replace('C_', '') for c in client_b.index]
            df_client_comp = pd.DataFrame({col_a: client_a, col_b: client_b}).sort_values(col_a, ascending=False)
            df_client_comp['diff_pct'] = ((df_client_comp[col_a] - df_client_comp[col_b]) / df_client_comp[col_b] * 100).replace([np.inf, -np.inf], np.nan)
            df_client_comp['diff'] = df_client_comp[col_a] - df_client_comp[col_b]

            df_client_long = pd.melt(df_client_comp.reset_index(), id_vars=['index', 'diff_pct', 'diff'], value_vars=[col_a, col_b], var_name='날짜', value_name='매출')
            df_client_long = pd.merge(df_client_long, df_client_comp[[col_a, col_b]], left_on='index', right_index=True)

            fig_client = px.bar(df_client_long, x='index', y='매출', color='날짜', barmode='group', 
                                custom_data=[col_a, col_b, 'diff'], color_discrete_map=color_map)
            
            fig_client.data[0].hovertemplate = hovertemplate
            fig_client.data[1].hovertemplate = '<extra></extra>'
            
            valid_pcts_client = df_client_comp['diff_pct'].dropna()
            top_3_client = valid_pcts_client.nlargest(3).tolist(); bottom_3_client = valid_pcts_client.nsmallest(3).tolist()
            text_labels_client = df_client_comp['diff_pct'].map('{:+.1f}%'.format, na_action='ignore').fillna('')
            text_colors_client = df_client_comp['diff_pct'].apply(lambda x: 'red' if x in top_3_client else ('blue' if x in bottom_3_client else 'black'))
            fig_client.add_trace(go.Scatter(
                x=df_client_comp.index, y=df_client_comp[[col_a, col_b]].max(axis=1), text=text_labels_client, mode='text',
                textposition='top center', textfont=dict(color=text_colors_client, size=12, weight='bold'), showlegend=False, hoverinfo='none'
            ))
            fig_client.update_layout(
                title={
                    'text': "<b>🏆 주요 거래처 매출 비교 (양일 Top 10)</b>",
                    'y':0.97, 'x':0.5, 'xanchor': 'center', 'yanchor': 'top',
                    'font': {'size': 20, 'weight': 'bold'}
                },
                yaxis_title="판매금액(원)", margin=dict(l=40, r=20, t=100, b=80),
                legend_title_text='',
                legend=dict(orientation="h", yanchor="bottom", y=-0.4, xanchor="center", x=0.5), hovermode='x unified'
            )
            fig_client.update_xaxes(title_text=None)
            
            # 2. 좌/우 2단 레이아웃 구성
            left_column = html.Div([
                html.Div(kpi_cards, style={'display': 'flex', 'gap': '15px', 'marginBottom': '30px'}),
                dcc.Graph(figure=create_responsive_figure(fig_brand, "bar"), style={'height': '550px'})
            ], style={'width': '50%', 'padding': '0 10px'})

            right_column = html.Div([
                dcc.Graph(figure=create_responsive_figure(fig_brand_pie, "pie"), style={'height': '380px'}),
                dcc.Graph(figure=create_responsive_figure(fig_client, "bar"), style={'height': '550px'})
            ], style={'width': '50%', 'padding': '0 10px'})

            final_layout = html.Div([left_column, right_column], style={'display': 'flex'})
            return html.Div([final_layout])

        elif mode == 'periodic':
            # 1. 기간별 데이터 집계
            data_a = df_a.sum(numeric_only=True).to_frame().T
            data_b = df_b.sum(numeric_only=True).to_frame().T
            
            # 2. 일자 비교와 동일한 레이아웃으로 기간 비교 구현
            # 2-1. KPI 카드 생성
            card_style = {'border': '1px solid #ddd', 'borderRadius': '8px', 'padding': '15px', 'textAlign': 'center', 'flex': '1', 'boxShadow': '2px 2px 5px lightgrey', 'backgroundColor': 'white', 'min-width': '150px'}
            kpi_cards = []
            metric_order = ['조회건수', '판매건수', '판매금액']
            units = {'판매금액': '원', '조회건수': '건', '판매건수': '건'}; emojis = {'판매금액': '💰', '조회건수': '👀', '판매건수': '🛒'}
            for metric in metric_order:
                val_a = data_a[metric].iloc[0]; val_b = data_b[metric].iloc[0]
                delta = ((val_a - val_b) / val_b * 100) if val_b != 0 else (100 if val_a > 0 else 0)
                delta_color = '#d9534f' if delta < 0 else '#5cb85c'
                kpi_cards.append(html.Div([
                    html.H5(f"총 {metric}", style={'fontSize': '18px'}), html.Hr(),
                    html.P(f"{emojis[metric]} A : {val_a:,.0f} {units[metric]}", style={'fontSize':18, 'fontWeight':'500', 'margin': '8px 0'}),
                    html.P(f"{emojis[metric]} B : {val_b:,.0f} {units[metric]}", style={'fontSize':18, 'fontWeight':'500', 'margin': '8px 0'}),
                    html.Hr(), html.H6(f"{delta:+.1f}%", style={'color': delta_color, 'fontWeight': 'bold', 'fontSize': 22})
                ], style=card_style))
            
            col_a, col_b = f'기간 A ({p_start_a} ~ {p_end_a})', f'기간 B ({p_start_b} ~ {p_end_b})'
            color_map = { col_a: CHART_COLORS['comparison']['period_a'], col_b: CHART_COLORS['comparison']['period_b'] }

            # 2-2. 브랜드별 매출 비중 파이 차트
            fig_brand_pie = make_subplots(rows=1, cols=2, specs=[[{'type':'domain'}, {'type':'domain'}]], subplot_titles=('기간 A', '기간 B'))
            brand_a_pie = data_a[brand_cols].T.iloc[:,0]; brand_a_pie.index = [b.replace("B_", "") for b in brand_a_pie.index]
            brand_b_pie = data_b[brand_cols].T.iloc[:,0]; brand_b_pie.index = [b.replace("B_", "") for b in brand_b_pie.index]
            fig_brand_pie.add_trace(go.Pie(labels=brand_a_pie.index, values=brand_a_pie.values, name="A"), 1, 1)
            fig_brand_pie.add_trace(go.Pie(labels=brand_b_pie.index, values=brand_b_pie.values, name="B"), 1, 2)
            fig_brand_pie.update_traces(hole=.4, hoverinfo="label+percent+name", textinfo='percent+label', textfont_size=12, insidetextfont=dict(weight='bold'))
            fig_brand_pie.update_layout(
                title={'text': "<b>🚗 브랜드별 매출 비중</b>", 'font': {'size': 22}, 'x': 0.5},
                margin=dict(t=80, b=40, l=20, r=20),
                showlegend=False
            )

            # 2-3. 브랜드별 매출 금액 막대 차트
            brand_a = data_a[brand_cols].T.iloc[:,0]; brand_a.index = [c.replace('B_', '') for c in brand_a.index]
            brand_b = data_b[brand_cols].T.iloc[:,0]; brand_b.index = [c.replace('B_', '') for c in brand_b.index]
            df_brand_comp = pd.DataFrame({col_a: brand_a, col_b: brand_b})
            df_brand_comp['diff_pct'] = ((df_brand_comp[col_a] - df_brand_comp[col_b]) / df_brand_comp[col_b] * 100).replace([np.inf, -np.inf], np.nan)
            df_brand_comp['diff'] = df_brand_comp[col_a] - df_brand_comp[col_b]
            
            df_brand_long = pd.melt(df_brand_comp.reset_index(), id_vars=['index', 'diff_pct', 'diff'], value_vars=[col_a, col_b], var_name='기간', value_name='매출')
            df_brand_long = pd.merge(df_brand_long, df_brand_comp[[col_a, col_b]], left_on='index', right_index=True)
            
            fig_brand = px.bar(df_brand_long, x='index', y='매출', color='기간', barmode='group', 
                            custom_data=[col_a, col_b, 'diff'], color_discrete_map=color_map)
            
            hovertemplate = ("<b>%{x}</b><br><br>" + "A 기간 매출: %{customdata[0]:,.0f}원<br>" + "B 기간 매출: %{customdata[1]:,.0f}원<br>" + "A-B 금액: %{customdata[2]:,.0f}원" + "<extra></extra>")
            fig_brand.data[0].hovertemplate = hovertemplate
            fig_brand.data[1].hovertemplate = '<extra></extra>'

            valid_pcts = df_brand_comp['diff_pct'].dropna()
            max_growth_pct = valid_pcts.max() if not valid_pcts.empty else None
            min_growth_pct = valid_pcts.min() if not valid_pcts.empty else None
            text_labels = df_brand_comp['diff_pct'].map('{:+.1f}%'.format, na_action='ignore').fillna('')
            text_colors = ['red' if x == max_growth_pct else ('blue' if x == min_growth_pct else 'black') for x in df_brand_comp['diff_pct']]
            fig_brand.add_trace(go.Scatter(
                x=df_brand_comp.index, y=df_brand_comp[[col_a, col_b]].max(axis=1), text=text_labels, mode='text',
                textposition='top center', textfont=dict(color=text_colors, size=12, weight='bold'), showlegend=False, hoverinfo='none'
            ))
            fig_brand.update_layout(
                title={
                    'text': "<b>🚗 브랜드별 매출 비교</b>",
                    'y':0.97, 'x':0.5, 'xanchor': 'center', 'yanchor': 'top',
                    'font': {'size': 20, 'weight': 'bold'}
                },
                yaxis_title="판매금액(원)", margin=dict(l=40, r=20, t=100, b=80),
                showlegend=False, hovermode='x unified'
            )
            fig_brand.update_xaxes(title_text=None)

            # 2-4. 주요 거래처 매출 비교 막대 차트
            top_clients_a = df_a[client_cols].sum().nlargest(10).index
            top_clients_b = df_b[client_cols].sum().nlargest(10).index
            top_clients = list(dict.fromkeys(list(top_clients_a) + list(top_clients_b)))
            
            client_a = df_a[top_clients].sum(); client_a.index = [c.replace('C_', '') for c in client_a.index]
            client_b = df_b[top_clients].sum(); client_b.index = [c.replace('C_', '') for c in client_b.index]
            
            df_client_comp = pd.DataFrame({col_a: client_a, col_b: client_b}).sort_values(col_a, ascending=False)
            df_client_comp['diff_pct'] = ((df_client_comp[col_a] - df_client_comp[col_b]) / df_client_comp[col_b] * 100).replace([np.inf, -np.inf], np.nan)
            df_client_comp['diff'] = df_client_comp[col_a] - df_client_comp[col_b]

            df_client_long = pd.melt(df_client_comp.reset_index(), id_vars=['index', 'diff_pct', 'diff'], value_vars=[col_a, col_b], var_name='기간', value_name='매출')
            df_client_long = pd.merge(df_client_long, df_client_comp[[col_a, col_b]], left_on='index', right_index=True)

            fig_client = px.bar(df_client_long, x='index', y='매출', color='기간', barmode='group', 
                                custom_data=[col_a, col_b, 'diff'], color_discrete_map=color_map)
            
            fig_client.data[0].hovertemplate = hovertemplate
            fig_client.data[1].hovertemplate = '<extra></extra>'
            
            valid_pcts_client = df_client_comp['diff_pct'].dropna()
            top_3_client = valid_pcts_client.nlargest(3).tolist(); bottom_3_client = valid_pcts_client.nsmallest(3).tolist()
            text_labels_client = df_client_comp['diff_pct'].map('{:+.1f}%'.format, na_action='ignore').fillna('')
            text_colors_client = df_client_comp['diff_pct'].apply(lambda x: 'red' if x in top_3_client else ('blue' if x in bottom_3_client else 'black'))
            fig_client.add_trace(go.Scatter(
                x=df_client_comp.index, y=df_client_comp[[col_a, col_b]].max(axis=1), text=text_labels_client, mode='text',
                textposition='top center', textfont=dict(color=text_colors_client, size=12, weight='bold'), showlegend=False, hoverinfo='none'
            ))
            fig_client.update_layout(
                title={
                    'text': "<b>🏆 주요 거래처 매출 비교 (기간별 Top 10)</b>",
                    'y':0.97, 'x':0.5, 'xanchor': 'center', 'yanchor': 'top',
                    'font': {'size': 20, 'weight': 'bold'}
                },
                yaxis_title="판매금액(원)", margin=dict(l=40, r=20, t=100, b=80),
                legend_title_text='',
                legend=dict(orientation="h", yanchor="bottom", y=-0.4, xanchor="center", x=0.5), hovermode='x unified'
            )
            fig_client.update_xaxes(title_text=None)
            
            # 2-5. 좌/우 2단 레이아웃 구성
            left_column = html.Div([
                html.Div(kpi_cards, style={'display': 'flex', 'gap': '15px', 'marginBottom': '30px'}),
                dcc.Graph(figure=create_responsive_figure(fig_brand, "bar"), style={'height': '550px'})
            ], style={'width': '50%', 'padding': '0 10px'})

            right_column = html.Div([
                dcc.Graph(figure=create_responsive_figure(fig_brand_pie, "pie"), style={'height': '380px'}),
                dcc.Graph(figure=create_responsive_figure(fig_client, "bar"), style={'height': '550px'})
            ], style={'width': '50%', 'padding': '0 10px'})

            final_layout = html.Div([left_column, right_column], style={'display': 'flex'})
            return html.Div([final_layout])

    # --- [복원] 브라우저 실행 코드 ---
    def open_browser(url):
        chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
        if os.path.exists(chrome_path):
            os.system(f'"{chrome_path}" --start-maximized {url}')
        else:
            webbrowser.open(url)

    port = 8052
    url = f"http://127.0.0.1:{port}"
    Timer(1.5, lambda: open_browser(url)).start()
    print(f"\n🚀 Dash 대시보드를 시작합니다: {url}")
    print("💡 사용법:")
    print("   - 브라우저에서 Ctrl+P 또는 '인쇄용 보기' 버튼으로 인쇄")
    print("   - 인쇄 설정에서 '가로' 방향 선택")
    print("   - 여백을 '최소'로 설정하면 더 많은 내용이 들어갑니다")
    app.run(port=port)        
# =====================================================================================
# 데이터 처리 및 파일 입출력 함수
# =====================================================================================
def get_standard_columns():
    """데이터프레임의 표준 컬럼 목록을 생성하여 반환합니다."""
    standard_cols = ['날짜', '조회건수', '판매건수', '판매금액']
    standard_cols.extend([f'B_{brand}' for brand in KEY_BRANDS])
    standard_cols.extend([f'C_{client}' for client in KEY_CLIENTS])
    return standard_cols

def normalize_dataframe_columns(df):
    """데이터프레임에 표준 컬럼이 누락된 경우, 0으로 채워서 추가합니다."""
    standard_cols = get_standard_columns()
    for col in standard_cols:
        if col not in df.columns: df[col] = 0
    return df[standard_cols]

def convert_existing_data_columns(df_existing):
    """기존에 저장된 엑셀 파일의 컬럼 형식을 현재 스크립트 형식(B_ / C_ 접두사)으로 변환합니다."""
    column_mapping = {col: f'B_{col}' for col in df_existing.columns if col in KEY_BRANDS}
    column_mapping.update({col: f'C_{col}' for col in df_existing.columns if col in KEY_CLIENTS})
    if column_mapping: df_existing = df_existing.rename(columns=column_mapping)
    return df_existing

def get_processed_files(log_file):
    """로그 파일에서 이미 처리된 파일 목록을 읽어와 set 형태로 반환합니다."""
    if not os.path.exists(log_file): return set()
    with open(log_file, 'r', encoding='utf-8') as f: return {line.strip() for line in f}

def update_log_file(log_file, new_files_to_log):
    """새롭게 처리한 파일 목록을 로그 파일에 추가합니다."""
    with open(log_file, 'a', encoding='utf-8') as f:
        for file_name in new_files_to_log: f.write(file_name + '\n')
    print(f"✅ 로그 파일 업데이트: {len(new_files_to_log)}개 파일 처리 완료")

def find_summary_files(directory, processed_files):
    """지정된 디렉토리에서 처리되지 않은 새로운 '_웹로그분석_요약.xlsx' 파일을 찾습니다."""
    path_pattern = os.path.join(directory, "**", "*_웹로그분석_요약.xlsx")
    new_files = [f for f in glob.glob(path_pattern, recursive=True) if os.path.basename(f) not in processed_files]
    if not new_files:
        print("📌 분석할 새로운 파일이 없습니다.")
        return []
    print(f"📊 총 {len(new_files)}개의 새로운 파일 발견")
    return new_files

def extract_data_from_file(file_path):
    """엑셀 파일 한 개에서 필요한 데이터를 추출하여 딕셔너리 형태로 반환합니다."""
    file_name = os.path.basename(file_path)
    date_match = re.search(r'(\d{6})', file_name)
    if not date_match: print(f"⚠️ 날짜 추출 실패: {file_name}"); return None
    try:
        report_date = datetime.strptime(date_match.group(1), '%y%m%d')
        if report_date.year < 2000: report_date = report_date.replace(year=report_date.year + 100)
    except ValueError: print(f"⚠️ 날짜 형식 오류: {date_match.group(1)}"); return None

    try:
        xls = pd.ExcelFile(file_path)
        required_sheets = ['구분 요약', '판매 요약', '주요 거래처 TOP20']
        if not all(sheet in xls.sheet_names for sheet in required_sheets): print(f"   ⚠️ 필수 시트 누락: {file_name}"); return None

        df_summary = pd.read_excel(xls, '구분 요약')
        df_sales_summary = pd.read_excel(xls, '판매 요약')
        df_clients = pd.read_excel(xls, '주요 거래처 TOP20')

        summary_keywords = ['총합', '이합', '전체', 'Total', '합계']
        summary_total_row = df_summary[df_summary['구분'].str.contains('|'.join(summary_keywords), na=False, case=False)]
        sales_total_row = df_sales_summary[df_sales_summary['그룹명'].str.contains('|'.join(summary_keywords), na=False, case=False)]
        if summary_total_row.empty or sales_total_row.empty: print(f"   ❌ 총합 행 없음: {file_name}"); return None

        def safe_extract_value(df_row, column_name, default=0):
            if df_row.empty or column_name not in df_row.columns: return default
            value = df_row[column_name].iloc[0]
            if pd.isna(value): return default
            if isinstance(value, str): value = value.replace(',', '').replace('원', '').strip()
            try: return int(float(value))
            except (ValueError, TypeError): return default

        daily_data = {"날짜": report_date}
        daily_data["조회건수"] = safe_extract_value(summary_total_row, '건수')
        daily_data["판매건수"] = safe_extract_value(sales_total_row, '판매건수')
        daily_data["판매금액"] = safe_extract_value(sales_total_row, '판매금액')

        for brand in KEY_BRANDS:
            brand_row = df_sales_summary[df_sales_summary['그룹명'].str.contains(brand, na=False, case=False)]
            daily_data[f"B_{brand}"] = safe_extract_value(brand_row, '판매금액')

        client_col = next((c for c in ['거래처명', '거래처'] if c in df_clients.columns), None)
        amount_col = next((c for c in ['판매금액', '매출액'] if c in df_clients.columns), None)
        for client in KEY_CLIENTS:
            if client_col and amount_col:
                client_search_term = client.replace('(주)', '').strip()
                client_row = df_clients[df_clients[client_col].str.contains(client_search_term, na=False, case=False, regex=False)]
                daily_data[f"C_{client}"] = safe_extract_value(client_row, amount_col)
            else: daily_data[f"C_{client}"] = 0

        print(f"   ✅ 데이터 추출 성공: {file_name}")
        return daily_data
    except Exception as e:
        print(f"   ❌ 파일 처리 오류: {file_name}, 오류: {e}"); return None

def write_data_to_excel(df, output_path):
    """통합된 데이터프레임을 지정된 경로에 엑셀 파일로 저장하고 서식을 적용합니다."""
    df_export = df.copy()
    if not pd.api.types.is_datetime64_any_dtype(df_export['날짜']):
        df_export['날짜'] = pd.to_datetime(df_export['날짜'], errors='coerce')

    display_columns = {col: col.replace('B_', '').replace('C_', '').replace('G_', '') for col in df_export.columns}
    df_display = df_export.rename(columns=display_columns)

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df_display.to_excel(writer, sheet_name="📈 데이터", index=False, freeze_panes=(1, 1))

    wb = load_workbook(output_path)
    ws_data = wb["📈 데이터"]

    header_fill = PatternFill(start_color="2E86AB", end_color="2E86AB", fill_type="solid")
    header_font = Font(name='맑은 고딕', size=11, bold=True, color="FFFFFF")
    center_align = Alignment(horizontal='center', vertical='center')
    right_align = Alignment(horizontal='right', vertical='center')
    thin_border = Border(left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'), top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3'))

    for cell in ws_data[1]: cell.fill = header_fill; cell.font = header_font; cell.alignment = center_align; cell.border = thin_border

    ws_data.column_dimensions['A'].width = 13
    for col_idx in range(2, ws_data.max_column + 1):
        ws_data.column_dimensions[get_column_letter(col_idx)].width = 15

    for row in ws_data.iter_rows(min_row=2, max_row=ws_data.max_row):
        for cell in row:
            cell.border = thin_border
            if isinstance(cell.value, (int, float)): cell.number_format = '#,##0'; cell.alignment = right_align
            elif isinstance(cell.value, datetime): cell.number_format = 'YYYY-MM-DD'; cell.alignment = center_align

    wb.save(output_path)
    print(f"✅ 엑셀 데이터 저장 완료: {os.path.basename(output_path)}")

# =====================================================================================
# 메인 실행 함수
# =====================================================================================
def main():
    """스크립트의 전체 실행 흐름을 제어하는 메인 함수."""
    print("=" * 60); print("🚀 웹로그 데이터 통합 v23.0 (Dash 대시보드)"); print("=" * 60)
    if not os.path.isdir(INPUT_DIR): print(f"❌ 오류: '{INPUT_DIR}' 폴더를 찾을 수 없습니다."); return

    output_path = os.path.join(INPUT_DIR, OUTPUT_FILENAME)
    log_file_path = os.path.join(INPUT_DIR, LOG_FILENAME)

    processed_files_set = get_processed_files(log_file_path)
    new_files = find_summary_files(INPUT_DIR, processed_files_set)

    df_combined = None

    if not new_files:
        if not os.path.exists(output_path):
            print("\n⚠️ 처리할 새 파일도 없고, 기존 통합 데이터 파일도 없습니다."); return
        print("\n✅ 새로운 파일 없음. 기존 데이터로 대시보드를 생성합니다.")
        df_combined = pd.read_excel(output_path, sheet_name="📈 데이터")
        df_combined = convert_existing_data_columns(df_combined)
    else:
        new_data_list, processed_for_log = [], []
        print(f"\n📂 {len(new_files)}개의 새로운 파일 처리 중..."); print("-" * 40)
        for idx, file_path in enumerate(sorted(new_files), 1):
            file_basename = os.path.basename(file_path)
            print(f"\n[{idx}/{len(new_files)}] {file_basename}")
            daily_data = extract_data_from_file(file_path)
            if daily_data:
                new_data_list.append(daily_data)
                processed_for_log.append(file_basename)

        df_new = pd.DataFrame(new_data_list) if new_data_list else pd.DataFrame()

        if os.path.exists(output_path):
            print(f"\n📂 기존 통합 파일과 새 데이터를 병합합니다.")
            df_existing = pd.read_excel(output_path, sheet_name="📈 데이터")
            df_existing['날짜'] = pd.to_datetime(df_existing['날짜'])
            df_existing = convert_existing_data_columns(df_existing)
            df_combined = pd.concat([df_existing, df_new], ignore_index=True)
        else:
            print(f"\n📄 신규 통합 파일을 생성합니다."); df_combined = df_new

        if df_combined.empty: print("\n⚠️ 처리할 데이터가 없습니다."); return

        print(f"\n🔧 데이터 정리 및 저장 중...")
        df_combined = normalize_dataframe_columns(df_combined)
        df_combined.drop_duplicates(subset='날짜', keep='last', inplace=True)
        df_combined.sort_values(by='날짜', inplace=True, ignore_index=True)

        write_data_to_excel(df_combined, output_path)
        update_log_file(log_file_path, processed_for_log)

    if df_combined is None or df_combined.empty: print("\n⚠️ 대시보드를 생성할 데이터가 없습니다."); return

    df_combined = df_combined.fillna(0)
    df_combined['날짜'] = pd.to_datetime(df_combined['날짜'], errors='coerce')

    if not df_combined.empty:
        print("\n📄 전주 대비 증가율 사전 계산 중...")
        df_with_daily_growth = add_daily_growth_rates(df_combined)
        df_with_all_growth = add_client_daily_growth_rates(df_with_daily_growth)
        df_weekly_summary = create_weekly_summary_df(df_with_all_growth)
        print("✅ 증가율 계산 완료.")

        run_dash_dashboard(df_with_all_growth, df_weekly_summary)
    else:
        print("\n⚠️ 최종 데이터가 비어 있어 대시보드를 실행할 수 없습니다.")

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n❌ 프로그램 실행 중 오류 발생: {e}")
        import traceback
        traceback.print_exc()
        input("엔터 키를 눌러 종료하세요...")