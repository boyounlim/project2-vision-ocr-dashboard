import os
import sys
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

# 0. Streamlit 기본 페이지 구성 및 스타일링 지정
st.set_page_config(
    page_title="멀티모달 OCR 분석 대시보드",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# 임원 보고용 커스텀 CSS 주입 (Navy, Mint, White 테마)
st.markdown("""
<style>
    /* 전체 배경 및 글꼴 서식 */
    .main {
        background-color: #F8F9FA;
        font-family: 'Malgun Gothic', 'Segoe UI', sans-serif;
    }
    
    /* 사이드바 스타일 */
    [data-testid="stSidebar"] {
        background-color: #1B365D;
        color: #FFFFFF;
    }
    [data-testid="stSidebar"] .stMarkdown, [data-testid="stSidebar"] p, [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2 {
        color: #FFFFFF !important;
    }
    
    /* 타이틀 바 디자인 */
    .title-container {
        background: linear-gradient(135deg, #1B365D 0%, #11223F 100%);
        padding: 2rem;
        border-radius: 12px;
        color: #FFFFFF;
        margin-bottom: 2rem;
        box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    }
    .title-container h1 {
        margin: 0;
        font-size: 2.2rem;
        font-weight: 700;
        color: #FFFFFF !important;
    }
    .title-container p {
        margin: 0.5rem 0 0 0;
        font-size: 1.1rem;
        color: #A2B4C5;
    }
    
    /* KPI 카드 스타일 */
    .kpi-card {
        background-color: #FFFFFF;
        border-radius: 8px;
        padding: 1.25rem;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.05);
        border-top: 4px solid #1B365D;
        text-align: center;
        transition: transform 0.2s;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
    }
    .kpi-label {
        font-size: 0.9rem;
        color: #6C757D;
        font-weight: 600;
        text-transform: uppercase;
        margin-bottom: 0.5rem;
    }
    .kpi-value {
        font-size: 2rem;
        font-weight: 700;
        color: #1B365D;
    }
    .kpi-sub {
        font-size: 0.8rem;
        color: #2ECC71;
        margin-top: 0.25rem;
    }
    
    /* 위젯 테두리 및 그림자 */
    .chart-container {
        background-color: #FFFFFF;
        border-radius: 8px;
        padding: 1.5rem;
        margin-bottom: 1.5rem;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.05);
    }
</style>
""", unsafe_allow_html=True)


# 1. 데이터 로드 헬퍼 함수 (캐싱 적용)
@st.cache_data
def load_cleaned_data():
    file_path = "data/processed/ocr_cleaned_dataset.xlsx"
    if not os.path.exists(file_path):
        return None
    try:
        df = pd.read_excel(file_path)
        # 문자열 스트립 적용
        for col in df.select_dtypes(include='object').columns:
            df[col] = df[col].astype(str).str.strip()
        return df
    except Exception as e:
        st.error(f"데이터 로드 실패: {e}")
        return None

df_raw = load_cleaned_data()

if df_raw is None:
    st.warning("⚠️ 정제된 데이터셋 파일(`data/processed/ocr_cleaned_dataset.xlsx`)을 찾을 수 없습니다.")
    st.info("먼저 전처리 및 데이터 정제 스크립트(`step4_data_cleaning.py`)를 가동해 주세요.")
    st.stop()

# 2. 사이드바 검색 필터 구성 (임원 요건 - 다중 선택 및 사이드바 제어)
st.sidebar.image("https://img.icons8.com/color/96/artificial-intelligence.png", width=64)
st.sidebar.markdown("## ⚙️ 분석 필터 컨트롤러")
st.sidebar.markdown("---")

# 2.1 문서 유형 선택 필터
doc_types_opts = ["전체 문서"] + list(df_raw['document_type'].unique())
selected_doc_type = st.sidebar.selectbox("📂 문서 유형 선택", doc_types_opts, index=0)

# 2.2 부서 선택 필터
# 설문지가 있을 경우 유의미한 부서 필터 (결측치 제외 및 문자열 타입 통일)
depts_in_data = [str(d).strip() for d in df_raw['respondent_dept'].unique() if pd.notna(d) and str(d).strip() != "" and str(d).strip().lower() != "nan"]
depts_opts = sorted(list(set(depts_in_data)))
selected_depts = st.sidebar.multiselect("🏢 부서 선택 (설문 피드백 대상)", depts_opts, default=depts_opts)

# 2.3 이미지 해상도 필터
resolution_opts = ["전체 해상도", "일반 고화질", "저해상도/오염 노이즈"]
selected_resolution = st.sidebar.radio("🖼️ 이미지 상태 조건", resolution_opts, index=0)

# 3. 사이드바 필터에 연동한 데이터 필터링 실행
df_filtered = df_raw.copy()

# 문서 유형 필터링
if selected_doc_type != "전체 문서":
    df_filtered = df_filtered[df_filtered['document_type'] == selected_doc_type]

# 부서 필터링 (설문 피드백인 경우 부서 연동, 영수증은 부서가 없으므로 함께 표출하기 위해 조건부 필터 적용)
if selected_depts:
    # 설문지는 선택된 부서에 포함되거나, 영수증인 경우(부서가 빈값) 통과
    df_filtered = df_filtered[
        (df_filtered['document_type'] == 'survey') & (df_filtered['respondent_dept'].isin(selected_depts)) |
        (df_filtered['document_type'] == 'receipt')
    ]

# 이미지 해상도 필터링
if selected_resolution == "일반 고화질":
    df_filtered = df_filtered[(df_filtered['is_low_resolution'] == False) & (df_filtered['has_noise'] == False)]
elif selected_resolution == "저해상도/오염 노이즈":
    df_filtered = df_filtered[(df_filtered['is_low_resolution'] == True) | (df_filtered['has_noise'] == True)]

# 4. 상단 타이틀 배너 영역 구성
st.markdown("""
<div class="title-container">
    <h1>📊 멀티모달 OCR 분석 대시보드</h1>
    <p>OpenCV 전처리 및 정제 마스터셋 기반 OCR 인식 정밀도 및 설문 부서 피드백 분석 보고서</p>
</div>
""", unsafe_allow_html=True)

# 5. [KPI 영역] 4개 가로 배치 카드 세트 (임원용 가로 배치 레이아웃 구현)
kpi_col1, kpi_col2, kpi_col3, kpi_col4 = st.columns(4)

# KPI 1: 전체 문서 수
total_docs = len(df_filtered)

# KPI 2: 평균 OCR 성공률 (Confidence가 0.0을 초과하고 에러 메시지가 없는 비율)
# 정제 완료된 마스터셋이므로, 원본 ocr_success 상태를 추출해 계산
raw_success_count = df_filtered[df_filtered['confidence'] >= 0.50].shape[0] # 실질 판독 성공 기준치
ocr_success_rate = (raw_success_count / total_docs * 100) if total_docs > 0 else 0.0

# KPI 3: 결측치 보완 건수 총합
imputed_date = df_filtered['date_imputed'].sum()
imputed_amount = df_filtered['amount_imputed'].sum()
imputed_scores = df_filtered['scores_imputed'].sum()
imputed_notes = df_filtered['note_imputed'].sum()
total_imputed_fields = imputed_date + imputed_amount + imputed_scores + imputed_notes

# KPI 4: 설문 평균 만족도 점수 (survey 한정)
df_surveys_only = df_filtered[df_filtered['document_type'] == 'survey']
avg_satisfaction = df_surveys_only['satisfaction_score'].mean() if len(df_surveys_only) > 0 else 0.0

with kpi_col1:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">총 분석 문서 수</div>
        <div class="kpi-value">{total_docs:,.0f}건</div>
        <div class="kpi-sub">Receipt: {len(df_filtered[df_filtered['document_type']=='receipt'])} / Survey: {len(df_filtered[df_filtered['document_type']=='survey'])}</div>
    </div>
    """, unsafe_allow_html=True)

with kpi_col2:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">평균 OCR 판독 성공률</div>
        <div class="kpi-value">{ocr_success_rate:.1f}%</div>
        <div class="kpi-sub" style="color: #1B365D;">평균 신뢰도: {df_filtered['confidence'].mean():.3f}</div>
    </div>
    """, unsafe_allow_html=True)

with kpi_col3:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">결측치 및 오타 보완 수</div>
        <div class="kpi-value" style="color: #E74C3C;">{total_imputed_fields:.0f}건</div>
        <div class="kpi-sub" style="color: #6C757D;">금액 {imputed_amount}건 / 점수 {imputed_scores}건 보간</div>
    </div>
    """, unsafe_allow_html=True)

with kpi_col4:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-label">종합 만족도 평균 평점</div>
        <div class="kpi-value" style="color: #1ABC9C;">{avg_satisfaction:.2f} / 5.0</div>
        <div class="kpi-sub">편의성: {df_surveys_only['usability_score'].mean():.2f} / 속도: {df_surveys_only['speed_score'].mean():.2f}</div>
    </div>
    """, unsafe_allow_html=True)

st.write("")
st.write("")

# 6. [시각화 그래프 영역]
chart_col1, chart_col2 = st.columns(2)

# Color Scheme: Navy / Slate Blue / Mint Green / Light Gray
color_palette_seq = ["#1B365D", "#2E4F7D", "#4B75AC", "#1ABC9C", "#76D7C4", "#D1F2EB"]

# 6.1 영수증 카테고리별 누적 총 금액 (도넛 차트)
with chart_col1:
    st.markdown('<div class="chart-container">', unsafe_allow_html=True)
    st.subheader("🍕 카테고리별 누적 집행 금액 (영수증)")
    
    df_receipts = df_filtered[df_filtered['document_type'] == 'receipt']
    if len(df_receipts) > 0:
        df_cat_amount = df_receipts.groupby('category')['total_amount'].sum().reset_index()
        
        fig_donut = px.pie(
            df_cat_amount, 
            values='total_amount', 
            names='category', 
            hole=0.45,
            color_discrete_sequence=color_palette_seq
        )
        # 가독성 높은 텍스트 레이블링 및 마진 처리
        fig_donut.update_traces(textinfo='percent+label', textposition='outside')
        fig_donut.update_layout(
            margin=dict(l=10, r=10, t=10, b=10),
            showlegend=False,
            height=320,
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)'
        )
        st.plotly_chart(fig_donut, use_container_width=True)
    else:
        st.info("💡 필터 조건에 부합하는 영수증 데이터가 없어 도넛 차트를 표시할 수 없습니다.")
    st.markdown('</div>', unsafe_allow_html=True)

# 6.2 부서별 평균 점수 분포 (다중 막대 그래프)
with chart_col2:
    st.markdown('<div class="chart-container">', unsafe_allow_html=True)
    st.subheader("🏢 설문 부서별 3대 영역 평균 평점 (만족도·편의성·속도)")
    
    if len(df_surveys_only) > 0:
        df_dept_scores = df_surveys_only.groupby('respondent_dept')[['satisfaction_score', 'usability_score', 'speed_score']].mean().reset_index()
        
        # Wide 포맷을 Long 포맷으로 가공하여 Plotly Grouped Bar 구현
        df_melted = df_dept_scores.melt(
            id_vars='respondent_dept', 
            value_vars=['satisfaction_score', 'usability_score', 'speed_score'],
            var_name='평가 영역', 
            value_name='평균 점수'
        )
        
        # 영역 이름 매핑
        df_melted['평가 영역'] = df_melted['평가 영역'].map({
            "satisfaction_score": "전체 만족도",
            "usability_score": "사용 편의성",
            "speed_score": "시스템 응답속도"
        })
        
        fig_bar = px.bar(
            df_melted, 
            x='respondent_dept', 
            y='평균 점수', 
            color='평가 영역',
            barmode='group',
            color_discrete_sequence=["#1B365D", "#4B75AC", "#1ABC9C"]
        )
        
        fig_bar.update_layout(
            xaxis_title="부서명",
            yaxis_title="평균 평점 (1~5점)",
            yaxis_range=[0, 5.2],
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            margin=dict(l=20, r=20, t=10, b=20),
            height=320,
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)'
        )
        st.plotly_chart(fig_bar, use_container_width=True)
    else:
        st.info("💡 필터 조건에 부합하는 설문지 데이터가 없어 막대 차트를 표시할 수 없습니다.")
    st.markdown('</div>', unsafe_allow_html=True)


# 7. [고급 교차 분석 - 이미지 화질에 따른 OCR 인식률 분석]
st.markdown('<div class="chart-container">', unsafe_allow_html=True)
st.subheader("🖼️ 원본 이미지 상태별 평균 판독 신뢰도 (OCR Confidence) 비교")

# 데이터 내 각 레코드에 대해 '정상 고화질' vs '저해상도/오염 이미지' 태깅 그룹 생성
df_analysis = df_raw.copy()
df_analysis['화질 등급'] = np.where(
    (df_analysis['is_low_resolution'] == True) | (df_analysis['has_noise'] == True),
    "⚠️ 저해상도 / 오염 노이즈 이미지",
    "✨ 일반 정상 이미지"
)

# 필터링 조건 연동을 위해 동일 필터링 구조 태깅
if selected_doc_type != "전체 문서":
    df_analysis = df_analysis[df_analysis['document_type'] == selected_doc_type]
if selected_depts:
    df_analysis = df_analysis[
        (df_analysis['document_type'] == 'survey') & (df_analysis['respondent_dept'].isin(selected_depts)) |
        (df_analysis['document_type'] == 'receipt')
    ]

# 그룹핑 평균 산출
df_group_conf = df_analysis.groupby('화질 등급')['confidence'].mean().reset_index()

fig_h_bar = px.bar(
    df_group_conf,
    y='화질 등급',
    x='confidence',
    orientation='h',
    text_auto='.3f',
    color='화질 등급',
    color_discrete_map={
        "✨ 일반 정상 이미지": "#1B365D",
        "⚠️ 저해상도 / 오염 노이즈 이미지": "#E67E22"
    }
)
fig_h_bar.update_layout(
    xaxis_title="평균 OCR 신뢰도 (Confidence Score)",
    yaxis_title="",
    xaxis_range=[0, 1.15],
    showlegend=False,
    margin=dict(l=10, r=10, t=10, b=10),
    height=180,
    paper_bgcolor='rgba(0,0,0,0)',
    plot_bgcolor='rgba(0,0,0,0)'
)
st.plotly_chart(fig_h_bar, use_container_width=True)
st.markdown('</div>', unsafe_allow_html=True)


# 8. [상세 데이터 테이블 조회 영역]
st.markdown('<div class="chart-container">', unsafe_allow_html=True)

# 탭 구현: 탭 1 - 전체 목록, 탭 2 - [실패 및 확인필요 특화 조회]
tab_all, tab_check = st.tabs(["📋 전체 정제 데이터 마스터셋 조회", "🚨 OCR 오타 및 보완 관리 대상 목록 ('확인필요' 포함)"])

with tab_all:
    st.markdown("전체 수량 중 필터 조건에 따라 조회된 리스트입니다.")
    # 임원용 검색 및 표시 제한 (너무 길지 않게 슬라이싱 및 스크롤)
    # 컬럼 열 정리
    disp_cols = ["record_id", "document_type", "doc_date", "respondent_dept", "category", 
                 "total_amount", "satisfaction_score", "usability_score", "speed_score", 
                 "handwritten_note", "confidence"]
    df_table_show = df_filtered[disp_cols].copy()
    
    # 가독성을 위한 한글 컬럼명 변환
    df_table_show.columns = ["Record ID", "문서 유형", "정제 날짜", "담당 부서", "지출 카테고리", 
                            "합계 금액", "만족도", "편의성", "처리속도", "수기 의견(메모)", "OCR 신뢰도"]
    
    st.dataframe(df_table_show, height=350, use_container_width=True)

with tab_check:
    st.markdown("정제 프로세스에서 **합계 금액 및 점수 보완이 발생했거나 수기메모가 판독 불가 상태였던 핵심 모니터링 건**들입니다.")
    
    # 특화 필터링: 보완이 True인 건들만 추출
    df_troubles = df_filtered[
        (df_filtered['amount_imputed'] == True) | 
        (df_filtered['scores_imputed'] == True) | 
        (df_filtered['note_imputed'] == True) |
        (df_filtered['confidence'] < 0.8) |
        (df_filtered['handwritten_note'] == '확인필요')
    ].copy()
    
    if len(df_troubles) > 0:
        disp_tr_cols = ["record_id", "document_type", "amount_imputed", "scores_imputed", 
                        "handwritten_note", "confidence", "is_low_resolution", "has_noise"]
        df_tr_show = df_troubles[disp_tr_cols]
        df_tr_show.columns = ["Record ID", "문서 유형", "금액 보완 여부", "점수 평균보간 여부", 
                              "수기 의견", "신뢰도", "저해상도 유무", "노이즈 유무"]
        
        st.warning(f"💡 현재 필터링 조건에서 집중 관리가 필요한 미세 불일치/보완 완료 데이터가 총 {len(df_tr_show)}건 검출되었습니다.")
        st.dataframe(df_tr_show, height=250, use_container_width=True)
    else:
        st.success("🎉 축하합니다! 현재 필터링된 조건에서는 수동 보완이나 오독이 의심되는 품질 관리 대상 데이터가 없습니다.")

st.markdown('</div>', unsafe_allow_html=True)

