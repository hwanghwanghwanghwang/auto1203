from __future__ import annotations

from datetime import date
from pathlib import Path
import os
import sys

import pandas as pd
import plotly.express as px
import streamlit as st

from report_engine import (
    DataValidationError,
    analyze,
    build_excel_report,
    build_word_report,
    load_workbooks,
    unique_output_path,
)


ROOT = Path(__file__).resolve().parent
INPUT_DIR = ROOT / "input"
OUTPUT_DIR = ROOT / "output"
TEMPLATE_PATH = ROOT / "templates" / "report_template.docx"
IS_CLOUD = any(
    os.environ.get(key, "").strip().lower() in {"1", "true", "yes"}
    for key in ("STREAMLIT_CLOUD", "IS_STREAMLIT_CLOUD", "STREAMLIT_SHARING")
)
LOCAL_FILES_ALLOWED = os.name == "nt" and not IS_CLOUD

st.set_page_config(
    page_title="생산실적 분석 · 보고 자동화",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .stApp { background: #f5f7fb; }
    [data-testid="stMetric"] {
      background: #ffffff; padding: 16px 18px; border-radius: 12px;
      border: 1px solid #e6eaf0; box-shadow: 0 2px 8px rgba(20,40,70,.04);
    }
    [data-testid="stMetricLabel"] { color: #64748b; font-size: .88rem; }
    [data-testid="stMetricValue"] { color: #12355b; font-weight: 700; }
    div[data-testid="stSidebar"] { background: #eef3f8; }
    .report-subtitle { color: #64748b; margin-top: -12px; }
    </style>
    """,
    unsafe_allow_html=True,
)


def _number(value: float, suffix: str = "") -> str:
    return f"{value:,.2f}{suffix}" if suffix == "%" else f"{value:,.0f}{suffix}"


def _sources_from_folder(folder: Path) -> list[tuple[str, Path]]:
    if not folder.exists():
        raise FileNotFoundError(f"폴더가 없습니다: {folder}")
    return [
        (path.name, path)
        for path in sorted(folder.iterdir())
        if path.is_file() and path.suffix.lower() in {".xlsx", ".xls", ".xlsm"}
    ]


def _plot_layout(fig, title: str):
    fig.update_layout(
        title=title,
        template="plotly_white",
        margin=dict(l=12, r=12, t=55, b=12),
        legend_title_text="",
        height=360,
    )
    return fig


def _render_charts(result: dict) -> None:
    daily = result["by_date"].copy()
    line = result["by_line"]
    product = result["by_product"]

    left, right = st.columns(2)
    with left:
        fig = px.line(
            daily, x="일자", y=["계획수량", "생산수량"],
            markers=True, color_discrete_sequence=["#90a4ae", "#1565c0"],
        )
        st.plotly_chart(_plot_layout(fig, "일자별 생산실적 추이"), use_container_width=True)
    with right:
        fig = px.bar(
            line, x="생산라인", y=["계획수량", "생산수량"], barmode="group",
            color_discrete_sequence=["#90a4ae", "#1565c0"],
        )
        st.plotly_chart(_plot_layout(fig, "생산라인별 계획 대비 실적"), use_container_width=True)

    left, right = st.columns(2)
    with left:
        fig = px.bar(line, x="생산라인", y="불량률(%)", color="불량률(%)", color_continuous_scale="OrRd")
        st.plotly_chart(_plot_layout(fig, "생산라인별 불량률"), use_container_width=True)
    with right:
        fig = px.bar(product, x="품목", y="생산수량", color="생산수량", color_continuous_scale="Blues")
        st.plotly_chart(_plot_layout(fig, "제품별 생산수량"), use_container_width=True)

    left, right = st.columns(2)
    with left:
        fig = px.bar(product, x="품목", y="불량률(%)", color="불량률(%)", color_continuous_scale="OrRd")
        st.plotly_chart(_plot_layout(fig, "제품별 불량률"), use_container_width=True)
    with right:
        fig = px.bar(line, x="생산라인", y="정지시간(분)", color="정지시간(분)", color_continuous_scale="Teal")
        st.plotly_chart(_plot_layout(fig, "생산라인별 설비 정지시간"), use_container_width=True)


def _render_downloads(result: dict, issues: pd.DataFrame, file_status: pd.DataFrame) -> None:
    if st.button("보고서 및 분석 Excel 생성", type="primary", use_container_width=True):
        progress = st.progress(0, text="보고서 생성 준비 중")
        try:
            progress.progress(25, text="Word 보고서 생성 중")
            word_bytes = build_word_report(result, issues, file_status, TEMPLATE_PATH)
            progress.progress(60, text="Excel 분석 자료 생성 중")
            excel_bytes = build_excel_report(result, issues, file_status)
            progress.progress(90, text="파일 저장 중")

            timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S_%f")
            word_name = f"생산실적_분석보고서_{timestamp}.docx"
            excel_name = f"생산실적_분석자료_{timestamp}.xlsx"
            saved_paths = []
            if LOCAL_FILES_ALLOWED:
                word_path = unique_output_path(OUTPUT_DIR, "생산실적_분석보고서", ".docx")
                excel_path = unique_output_path(OUTPUT_DIR, "생산실적_분석자료", ".xlsx")
                word_path.write_bytes(word_bytes)
                excel_path.write_bytes(excel_bytes)
                saved_paths = [str(word_path), str(excel_path)]

            st.session_state["generated_files"] = {
                "word": (word_name, word_bytes),
                "excel": (excel_name, excel_bytes),
                "saved_paths": saved_paths,
            }
            progress.progress(100, text="생성 완료")
        except (OSError, ValueError, ImportError) as exc:
            progress.empty()
            st.error(f"파일 생성 중 오류가 발생했습니다: {exc}")

    generated = st.session_state.get("generated_files")
    if generated:
        st.success("필터 조건을 반영한 보고서와 Excel 분석 자료가 준비되었습니다.")
        if generated["saved_paths"]:
            st.caption("로컬 저장 위치: " + " · ".join(generated["saved_paths"]))
        first, second = st.columns(2)
        with first:
            st.download_button(
                "Word 보고서 다운로드",
                data=generated["word"][1],
                file_name=generated["word"][0],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        with second:
            st.download_button(
                "Excel 분석 자료 다운로드",
                data=generated["excel"][1],
                file_name=generated["excel"][0],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )


st.title("🏭 생산실적 분석 · 업무 보고 자동화")
st.markdown(
    '<p class="report-subtitle">여러 생산실적 파일을 통합하고, 필터와 기준을 반영한 분석·보고서를 생성합니다.</p>',
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("데이터 및 분석 조건")
    if LOCAL_FILES_ALLOWED:
        source_mode = st.radio(
            "데이터 입력 방법",
            ["엑셀 파일 업로드", "input 폴더 자동 탐색", "로컬 폴더 직접 지정"],
            help="로컬 Windows에서만 PC 폴더 경로를 사용할 수 있습니다.",
        )
    else:
        source_mode = "엑셀 파일 업로드"
        st.info("클라우드 모드에서는 파일 업로드와 다운로드를 사용합니다.")

    selected_sources: list[tuple[str, object]] = []
    if source_mode == "엑셀 파일 업로드":
        uploads = st.file_uploader(
            "생산실적 엑셀 파일 (여러 개 선택 가능)",
            type=["xlsx", "xls", "xlsm"],
            accept_multiple_files=True,
            help="첫 번째 시트의 필수 열을 자동으로 확인합니다.",
        )
        selected_sources = [(upload.name, upload) for upload in uploads or []]
    elif source_mode == "input 폴더 자동 탐색":
        st.caption(f"검색 폴더: {INPUT_DIR}")
        if st.button("input 폴더 파일 불러오기", use_container_width=True):
            try:
                st.session_state["local_sources"] = _sources_from_folder(INPUT_DIR)
            except OSError as exc:
                st.error(f"폴더를 읽을 수 없습니다: {exc}")
        selected_sources = st.session_state.get("local_sources", [])
    else:
        folder_text = st.text_input("분석 대상 폴더 경로", value=str(INPUT_DIR))
        if st.button("지정 폴더 파일 불러오기", use_container_width=True):
            try:
                st.session_state["local_sources"] = _sources_from_folder(Path(folder_text).expanduser())
                st.session_state["local_folder_label"] = folder_text
            except OSError as exc:
                st.error(f"폴더를 읽을 수 없습니다: {exc}")
        selected_sources = st.session_state.get("local_sources", [])
        if st.session_state.get("local_folder_label"):
            st.caption(f"현재 선택: {st.session_state['local_folder_label']}")

    if selected_sources:
        st.success(f"분석 대상 파일 {len(selected_sources)}개")
        with st.expander("분석 대상 파일 목록", expanded=False):
            for name, _ in selected_sources:
                st.write(f"• {name}")

    st.divider()
    st.subheader("분석 기준")
    achievement_target = st.number_input("생산 달성률 목표 (%)", min_value=0.0, max_value=500.0, value=100.0, step=1.0)
    defect_limit = st.number_input("불량률 허용 기준 (%)", min_value=0.0, max_value=100.0, value=2.0, step=0.1)

if not selected_sources:
    st.info("왼쪽에서 엑셀 파일을 업로드하거나 로컬 폴더를 선택해 주세요.")
    st.markdown(
        """
        **지원되는 필수 열**  
        일자 · 생산라인 · 품목 · 계획수량 · 생산수량 · 불량수량 · 정지시간(분)

        정확히 같은 중복 행과 분석할 수 없는 행은 자동 제외하고, 검증 내역을 함께 표시합니다.
        """
    )
    st.stop()

try:
    with st.spinner("파일 통합 및 데이터 검증 중..."):
        combined, issues, file_status = load_workbooks(selected_sources)
except DataValidationError as exc:
    st.error(str(exc))
    st.stop()

st.subheader("입력 데이터 확인")
summary_left, summary_right = st.columns([1, 2])
with summary_left:
    st.metric("분석 가능한 행 수", f"{len(combined):,}")
    st.metric("검증 항목 수", f"{len(issues):,}")
with summary_right:
    st.dataframe(file_status, use_container_width=True, hide_index=True)

if not issues.empty:
    st.warning(f"확인이 필요한 데이터 항목이 {len(issues):,}건 있습니다. 분석에서 제외된 행 또는 중복 내역을 확인하세요.")
    with st.expander("데이터 검증 상세 내역"):
        st.dataframe(issues, use_container_width=True, hide_index=True)

st.caption("분석 미리보기 (최대 200행)")
preview = combined.drop(columns=["_파일", "_원본행"], errors="ignore")
st.dataframe(preview.head(200), use_container_width=True, hide_index=True)

st.sidebar.divider()
st.sidebar.subheader("분석 데이터 필터")
min_day = combined["일자"].min().date()
max_day = combined["일자"].max().date()
selected_period = st.sidebar.date_input(
    "분석 기간",
    value=(min_day, max_day),
    min_value=min_day,
    max_value=max_day,
)
lines = st.sidebar.multiselect("생산라인", options=sorted(combined["생산라인"].unique()), default=sorted(combined["생산라인"].unique()))
products = st.sidebar.multiselect("제품", options=sorted(combined["품목"].unique()), default=sorted(combined["품목"].unique()))
if not lines or not products:
    st.warning("분석할 생산라인과 제품을 각각 하나 이상 선택해 주세요.")
    st.stop()
if isinstance(selected_period, tuple) and len(selected_period) == 2:
    start_date, end_date = selected_period
elif isinstance(selected_period, date):
    start_date = end_date = selected_period
else:
    start_date, end_date = min_day, max_day

try:
    result = analyze(
        combined,
        start_date=start_date,
        end_date=end_date,
        lines=lines,
        products=products,
        achievement_target=achievement_target,
        defect_limit=defect_limit,
    )
except DataValidationError as exc:
    st.warning(str(exc))
    st.stop()

st.subheader("핵심 생산 KPI")
kpi = result["kpis"]
cards = [
    ("계획 생산수량", _number(kpi["계획수량"])),
    ("실제 생산수량", _number(kpi["생산수량"])),
    ("생산 달성률", _number(kpi["달성률(%)"], "%")),
    ("불량수량", _number(kpi["불량수량"])),
    ("불량률", _number(kpi["불량률(%)"], "%")),
    ("양품수량", _number(kpi["양품수량"])),
    ("누적 정지시간", _number(kpi["정지시간(분)"], "분")),
]
for start in (0, 4):
    cols = st.columns(4 if start == 0 else 3)
    for col, (label, value) in zip(cols, cards[start : start + len(cols)]):
        col.metric(label, value)

target_failed = kpi["달성률(%)"] < achievement_target
defect_failed = kpi["불량률(%)"] > defect_limit
if target_failed or defect_failed:
    st.warning("설정 기준을 초과하거나 미달한 항목이 있습니다. 아래 분석 의견과 표를 확인하세요.")
else:
    st.success("전체 생산실적이 설정된 달성률 및 불량률 기준을 충족합니다.")

st.subheader("생산실적 시각화")
_render_charts(result)

st.subheader("라인별 · 제품별 분석")
tab_line, tab_product, tab_date = st.tabs(["생산라인별", "제품별", "날짜별"])
with tab_line:
    st.dataframe(result["by_line"], use_container_width=True, hide_index=True)
with tab_product:
    st.dataframe(result["by_product"], use_container_width=True, hide_index=True)
with tab_date:
    st.dataframe(result["by_date"], use_container_width=True, hide_index=True)

st.subheader("자동 분석 의견 및 후속 조치")
for comment in result["comments"]:
    st.markdown(f"- {comment}")
with st.expander("권고 후속 조치"):
    for action in result["actions"]:
        st.markdown(f"- {action}")

st.subheader("보고서 및 분석 자료")
_render_downloads(result, issues, file_status)
