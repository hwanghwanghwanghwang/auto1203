from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
from typing import Any, Iterable

import pandas as pd


REQUIRED_COLUMNS = [
    "일자",
    "생산라인",
    "품목",
    "계획수량",
    "생산수량",
    "불량수량",
    "정지시간(분)",
]
NUMERIC_COLUMNS = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]
ALIASES = {
    "일자": {"일자", "날짜", "생산일자", "date"},
    "생산라인": {"생산라인", "라인", "라인명", "productionline", "line"},
    "품목": {"품목", "제품", "제품명", "품명", "item", "product"},
    "계획수량": {"계획수량", "생산계획수량", "계획", "plannedqty", "planqty"},
    "생산수량": {"생산수량", "실적수량", "실제생산수량", "생산실적", "producedqty", "actualqty"},
    "불량수량": {"불량수량", "불량", "defectqty", "defectiveqty"},
    "정지시간(분)": {
        "정지시간(분)", "정지시간", "설비정지시간(분)", "설비정지시간",
        "비가동시간(분)", "downtime", "downtimeminutes",
    },
}
NORMALIZED_ALIASES = {
    column: {re.sub(r"[\s_]+", "", alias).casefold() for alias in aliases | {column}}
    for column, aliases in ALIASES.items()
}

DISPLAY_RENAME = {
    "계획수량": "계획수량",
    "생산수량": "생산수량",
    "불량수량": "불량수량",
    "정지시간(분)": "정지시간(분)",
}


class DataValidationError(ValueError):
    """Raised when no workbook contains analyzable production rows."""


def _issue(
    issues: list[dict[str, Any]],
    file_name: str,
    row: Any,
    message: str,
    action: str,
    severity: str = "오류",
) -> None:
    issues.append(
        {
            "파일": file_name,
            "행": row,
            "심각도": severity,
            "내용": message,
            "처리": action,
        }
    )


def _canonicalize_columns(frame: pd.DataFrame) -> pd.DataFrame:
    renamed: dict[Any, str] = {}
    seen: set[str] = set()
    for original in frame.columns:
        normalized = re.sub(r"[\s_]+", "", str(original).strip()).casefold()
        match = next(
            (canonical for canonical, aliases in NORMALIZED_ALIASES.items() if normalized in aliases),
            None,
        )
        if match:
            if match in seen:
                raise ValueError(f"열 '{match}'이(가) 중복되어 있습니다.")
            renamed[original] = match
            seen.add(match)
    return frame.rename(columns=renamed)


def _parse_dates(values: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(values):
        return pd.to_datetime(values, unit="D", origin="1899-12-30", errors="coerce")
    return pd.to_datetime(values, errors="coerce", format="mixed")


def load_workbooks(
    sources: Iterable[tuple[str, Any]],
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Read, normalize, validate, and combine a collection of Excel workbooks."""
    valid_frames: list[pd.DataFrame] = []
    issues: list[dict[str, Any]] = []
    file_rows: list[dict[str, Any]] = []

    for file_name, source in sources:
        try:
            if hasattr(source, "seek"):
                source.seek(0)
            raw = pd.read_excel(source, sheet_name=0)
        except Exception as exc:
            _issue(issues, file_name, "", f"엑셀 파일을 읽을 수 없습니다: {exc}", "파일 제외")
            file_rows.append({"파일": file_name, "상태": "읽기 오류", "행 수": 0})
            continue

        try:
            data = _canonicalize_columns(raw.copy())
        except ValueError as exc:
            _issue(issues, file_name, "", str(exc), "파일 제외")
            file_rows.append({"파일": file_name, "상태": "열 구조 오류", "행 수": 0})
            continue

        missing = [column for column in REQUIRED_COLUMNS if column not in data.columns]
        if missing:
            _issue(
                issues,
                file_name,
                "",
                f"필수 열 누락: {', '.join(missing)}",
                "파일 제외",
            )
            file_rows.append({"파일": file_name, "상태": "필수 열 누락", "행 수": 0})
            continue

        data = data[REQUIRED_COLUMNS].copy()
        data["_파일"] = file_name
        data["_원본행"] = range(2, len(data) + 2)
        blocking = pd.Series(False, index=data.index)

        parsed_dates = _parse_dates(data["일자"])
        for idx in data.index[parsed_dates.isna()]:
            _issue(issues, file_name, data.at[idx, "_원본행"], "일자가 비어 있거나 날짜 형식이 아닙니다.", "행 제외")
            blocking.at[idx] = True
        data["일자"] = parsed_dates.dt.normalize()

        for column in ["생산라인", "품목"]:
            values = data[column].astype("string").str.strip()
            invalid = values.isna() | values.eq("") | values.eq("<NA>")
            for idx in data.index[invalid]:
                _issue(issues, file_name, data.at[idx, "_원본행"], f"'{column}' 값이 비어 있습니다.", "행 제외")
                blocking.at[idx] = True
            data[column] = values

        for column in NUMERIC_COLUMNS:
            raw_values = data[column]
            cleaned = raw_values.astype("string").str.replace(",", "", regex=False).str.strip()
            converted = pd.to_numeric(cleaned, errors="coerce")
            invalid = converted.isna()
            for idx in data.index[invalid]:
                _issue(
                    issues,
                    file_name,
                    data.at[idx, "_원본행"],
                    f"'{column}' 값이 비어 있거나 숫자가 아닙니다.",
                    "행 제외",
                )
                blocking.at[idx] = True
            data[column] = converted

        complete = data.loc[~blocking].copy()
        duplicate_mask = complete.duplicated(subset=REQUIRED_COLUMNS, keep="first")
        for idx in complete.index[duplicate_mask]:
            _issue(
                issues,
                file_name,
                complete.at[idx, "_원본행"],
                "모든 필드가 같은 중복 행입니다.",
                "중복 행 제외",
                "주의",
            )
        complete = complete.loc[~duplicate_mask].copy()

        anomaly = pd.Series(False, index=complete.index)
        for column in NUMERIC_COLUMNS:
            negative = complete[column] < 0
            for idx in complete.index[negative]:
                _issue(
                    issues,
                    file_name,
                    complete.at[idx, "_원본행"],
                    f"'{column}' 값이 음수입니다.",
                    "행 제외",
                )
                anomaly.at[idx] = True
        excessive_defects = complete["불량수량"] > complete["생산수량"]
        for idx in complete.index[excessive_defects]:
            _issue(
                issues,
                file_name,
                complete.at[idx, "_원본행"],
                "불량수량이 생산수량보다 큽니다.",
                "행 제외",
            )
            anomaly.at[idx] = True

        accepted = complete.loc[~anomaly].copy()
        valid_frames.append(accepted)
        excluded_count = len(data) - len(accepted)
        file_rows.append(
            {
                "파일": file_name,
                "상태": "정상" if excluded_count == 0 else "검증 후 일부 제외",
                "행 수": len(accepted),
                "제외 행": excluded_count,
            }
        )

    if not valid_frames or sum(len(frame) for frame in valid_frames) == 0:
        message = (
            "선택한 파일에서 분석 가능한 생산실적 행을 찾지 못했습니다. "
            "필수 열과 데이터 검증 결과를 확인해 주세요."
        )
        if issues:
            details = "; ".join(
                f"{item['파일']}: {item['내용']}" for item in issues[:8]
            )
            message = f"{message}\n주요 확인 사항: {details}"
        raise DataValidationError(message)

    combined = pd.concat(valid_frames, ignore_index=True)
    cross_file_duplicates = combined.duplicated(subset=REQUIRED_COLUMNS, keep="first")
    for idx in combined.index[cross_file_duplicates]:
        _issue(
            issues,
            str(combined.at[idx, "_파일"]),
            combined.at[idx, "_원본행"],
            "다른 입력 파일과 모든 필드가 같은 중복 행입니다.",
            "중복 행 제외",
            "주의",
        )
    if cross_file_duplicates.any():
        duplicate_counts = combined.loc[cross_file_duplicates, "_파일"].value_counts()
        for index, file_row in file_status.iterrows():
            removed = int(duplicate_counts.get(file_row["파일"], 0))
            if removed:
                file_status.at[index, "행 수"] = int(file_row["행 수"]) - removed
                file_status.at[index, "제외 행"] = int(file_row.get("제외 행", 0) or 0) + removed
        combined = combined.loc[~cross_file_duplicates].copy()
    combined["양품수량"] = combined["생산수량"] - combined["불량수량"]
    combined = combined.sort_values(["일자", "생산라인", "품목"], kind="stable").reset_index(drop=True)
    issue_frame = pd.DataFrame(issues, columns=["파일", "행", "심각도", "내용", "처리"])
    file_frame = pd.DataFrame(file_rows, columns=["파일", "상태", "행 수", "제외 행"])
    return combined, issue_frame, file_frame


def _ratio(numerator: float, denominator: float) -> float:
    return float(numerator / denominator * 100) if denominator else 0.0


def _aggregate(data: pd.DataFrame, group: str) -> pd.DataFrame:
    result = (
        data.groupby(group, dropna=False, as_index=False)
        .agg(
            계획수량=("계획수량", "sum"),
            생산수량=("생산수량", "sum"),
            불량수량=("불량수량", "sum"),
            양품수량=("양품수량", "sum"),
            **{"정지시간(분)": ("정지시간(분)", "sum")},
        )
    )
    result["달성률(%)"] = result.apply(
        lambda row: _ratio(row["생산수량"], row["계획수량"]), axis=1
    )
    result["불량률(%)"] = result.apply(
        lambda row: _ratio(row["불량수량"], row["생산수량"]), axis=1
    )
    return result


def analyze(
    data: pd.DataFrame,
    *,
    start_date: Any = None,
    end_date: Any = None,
    lines: list[str] | None = None,
    products: list[str] | None = None,
    achievement_target: float = 100.0,
    defect_limit: float = 2.0,
) -> dict[str, Any]:
    """Analyze the same filtered rows used by dashboards and generated reports."""
    filtered = data.copy()
    if start_date is not None:
        filtered = filtered[filtered["일자"] >= pd.Timestamp(start_date)]
    if end_date is not None:
        filtered = filtered[filtered["일자"] <= pd.Timestamp(end_date)]
    if lines:
        filtered = filtered[filtered["생산라인"].isin(lines)]
    if products:
        filtered = filtered[filtered["품목"].isin(products)]
    if filtered.empty:
        raise DataValidationError("현재 필터 조건에 해당하는 데이터가 없습니다.")

    plan = float(filtered["계획수량"].sum())
    produced = float(filtered["생산수량"].sum())
    defects = float(filtered["불량수량"].sum())
    good = float(filtered["양품수량"].sum())
    downtime = float(filtered["정지시간(분)"].sum())
    kpis = {
        "계획수량": plan,
        "생산수량": produced,
        "달성률(%)": _ratio(produced, plan),
        "불량수량": defects,
        "불량률(%)": _ratio(defects, produced),
        "양품수량": good,
        "정지시간(분)": downtime,
    }

    by_line = _aggregate(filtered, "생산라인").sort_values("생산라인").reset_index(drop=True)
    by_product = _aggregate(filtered, "품목").sort_values("품목").reset_index(drop=True)
    by_date = _aggregate(filtered, "일자").sort_values("일자").reset_index(drop=True)
    below_target = by_line[by_line["달성률(%)"] < achievement_target].copy()
    over_defects = by_line[by_line["불량률(%)"] > defect_limit].copy()
    product_over_defects = by_product[by_product["불량률(%)"] > defect_limit].copy()

    comments: list[str] = []
    if plan == 0:
        comments.append("분석 대상의 계획수량 합계가 0이므로 전체 달성률을 계산할 수 없습니다(0%로 표시).")
    elif kpis["달성률(%)"] >= achievement_target:
        comments.append(
            f"전체 생산 달성률은 {kpis['달성률(%)']:.1f}%로 설정 목표 {achievement_target:.1f}%를 충족했습니다."
        )
    else:
        comments.append(
            f"전체 생산 달성률은 {kpis['달성률(%)']:.1f}%로 설정 목표 {achievement_target:.1f}%에 미달합니다."
        )

    if produced == 0:
        comments.append("실제 생산수량 합계가 0이므로 불량률을 계산할 수 없습니다(0%로 표시).")
    elif kpis["불량률(%)"] > defect_limit:
        comments.append(
            f"전체 불량률은 {kpis['불량률(%)']:.2f}%로 허용 기준 {defect_limit:.2f}%를 초과합니다."
        )
    else:
        comments.append(
            f"전체 불량률은 {kpis['불량률(%)']:.2f}%로 허용 기준 {defect_limit:.2f}% 이내입니다."
        )

    if not by_line.empty:
        best = by_line.sort_values(["달성률(%)", "생산수량"], ascending=False).iloc[0]
        comments.append(
            f"생산 달성률이 가장 높은 라인은 {best['생산라인']}({best['달성률(%)']:.1f}%)입니다."
        )
    comments.extend(
        f"{row['생산라인']}은 달성률 {row['달성률(%)']:.1f}%로 목표 미달 항목입니다."
        for _, row in below_target.iterrows()
    )
    comments.extend(
        f"{row['생산라인']}은 불량률 {row['불량률(%)']:.2f}%로 허용 기준 초과 항목입니다."
        for _, row in over_defects.iterrows()
    )
    comments.extend(
        f"{row['품목']}은 불량률 {row['불량률(%)']:.2f}%로 허용 기준 초과 항목입니다."
        for _, row in product_over_defects.iterrows()
    )
    if below_target.empty and over_defects.empty and product_over_defects.empty:
        comments.append("설정한 기준에서 별도 목표 미달 또는 라인 불량률 초과 항목이 없습니다.")
    comments.append(
        "정지시간·불량 발생 원인은 제공 데이터만으로 단정할 수 없습니다. "
        "해당 일자의 설비 이력, 작업 조건, 품질 검사 결과를 함께 확인해 주세요."
    )

    actions = [
        "목표 미달 라인은 일자별 계획·실적 및 정지시간 기록을 대조하고, 현장 담당자와 원인을 확인합니다."
        if not below_target.empty
        else "현재 기준에서 목표 미달 라인은 없으며, 추세를 지속 모니터링합니다.",
        "불량률 초과 항목은 품목·생산일자별 불량 유형과 검사 기록을 확인한 뒤 개선 조치를 수립합니다."
        if not over_defects.empty or not product_over_defects.empty
        else "불량률은 설정 기준 이내이며, 검사 및 공정 관리 기준을 유지합니다.",
        "정지시간이 높은 일자를 확인하고 설비 점검·정비 이력과 비교합니다. 원인 확인 전에는 개선 원인을 확정하지 않습니다.",
    ]

    return {
        "data": filtered,
        "kpis": kpis,
        "by_line": by_line,
        "by_product": by_product,
        "by_date": by_date,
        "below_target": below_target,
        "over_defects": over_defects,
        "product_over_defects": product_over_defects,
        "comments": comments,
        "actions": actions,
        "thresholds": {
            "achievement_target": float(achievement_target),
            "defect_limit": float(defect_limit),
        },
        "period": (filtered["일자"].min(), filtered["일자"].max()),
    }


def unique_output_path(folder: Path, stem: str, suffix: str) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    candidate = folder / f"{stem}_{timestamp}{suffix}"
    counter = 1
    while candidate.exists():
        candidate = folder / f"{stem}_{timestamp}_{counter}{suffix}"
        counter += 1
    return candidate


def _excel_bytes(
    result: dict[str, Any],
    issues: pd.DataFrame,
    file_status: pd.DataFrame,
) -> bytes:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    output = BytesIO()
    kpis = result["kpis"]
    summary = pd.DataFrame(
        [
            {"항목": key, "값": value}
            for key, value in kpis.items()
        ]
        + [
            {"항목": "분석 시작일", "값": result["period"][0].date()},
            {"항목": "분석 종료일", "값": result["period"][1].date()},
            {"항목": "달성률 목표(%)", "값": result["thresholds"]["achievement_target"]},
            {"항목": "불량률 허용 기준(%)", "값": result["thresholds"]["defect_limit"]},
            {"항목": "분석 행 수", "값": len(result["data"])},
        ]
    )
    data = result["data"].drop(columns=["_파일", "_원본행"], errors="ignore")
    audit = issues.copy()
    if not file_status.empty:
        audit = pd.concat(
            [
                audit,
                pd.DataFrame(
                    [
                        {"파일": row["파일"], "행": "", "심각도": row["상태"], "내용": f"처리 행 수: {row.get('행 수', 0)}", "처리": ""}
                        for _, row in file_status.iterrows()
                    ]
                ),
            ],
            ignore_index=True,
        )

    sheet_data = [
        ("종합 요약", summary),
        ("통합 생산실적", data),
        ("생산라인별 분석", result["by_line"]),
        ("제품별 분석", result["by_product"]),
        ("날짜별 분석", result["by_date"]),
        ("이상 항목 및 데이터 검증 결과", audit),
    ]
    with pd.ExcelWriter(output, engine="openpyxl", date_format="yyyy-mm-dd", datetime_format="yyyy-mm-dd") as writer:
        for sheet_name, frame in sheet_data:
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
        workbook = writer.book
        for worksheet in workbook.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            for cell in worksheet[1]:
                cell.font = Font(name="맑은 고딕", bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="17365D")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            worksheet.row_dimensions[1].height = 24
            for column_cells in worksheet.columns:
                letter = get_column_letter(column_cells[0].column)
                max_length = max(
                    (len(str(cell.value)) for cell in column_cells if cell.value is not None),
                    default=8,
                )
                worksheet.column_dimensions[letter].width = min(max(max_length + 2, 12), 32)
            headers = {cell.value: cell.column for cell in worksheet[1]}
            for header in ["달성률(%)", "불량률(%)"]:
                if header in headers:
                    col = headers[header]
                    for row in range(2, worksheet.max_row + 1):
                        worksheet.cell(row, col).number_format = "0.00"
            for header in ["일자"]:
                if header in headers:
                    col = headers[header]
                    for row in range(2, worksheet.max_row + 1):
                        worksheet.cell(row, col).number_format = "yyyy-mm-dd"
            if worksheet.title in {"생산라인별 분석", "제품별 분석"}:
                percent_col = headers.get("달성률(%)")
                defect_col = headers.get("불량률(%)")
                for row in range(2, worksheet.max_row + 1):
                    if percent_col and worksheet.cell(row, percent_col).value < result["thresholds"]["achievement_target"]:
                        for cell in worksheet[row]:
                            cell.fill = PatternFill("solid", fgColor="FCE4D6")
                    if defect_col and worksheet.cell(row, defect_col).value > result["thresholds"]["defect_limit"]:
                        for cell in worksheet[row]:
                            cell.fill = PatternFill("solid", fgColor="F4CCCC")
    return output.getvalue()


def _make_charts(result: dict[str, Any]) -> list[tuple[str, BytesIO]]:
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    plt.rcParams["font.family"] = ["Malgun Gothic", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    charts: list[tuple[str, BytesIO]] = []
    datasets = [
        ("일자별 생산실적 추이", result["by_date"], "일자", ["계획수량", "생산수량"]),
        ("생산라인별 계획 대비 실적", result["by_line"], "생산라인", ["계획수량", "생산수량"]),
        ("생산라인별 불량률", result["by_line"], "생산라인", ["불량률(%)"]),
        ("제품별 생산수량", result["by_product"], "품목", ["생산수량"]),
        ("제품별 불량률", result["by_product"], "품목", ["불량률(%)"]),
        ("생산라인별 설비 정지시간", result["by_line"], "생산라인", ["정지시간(분)"]),
    ]
    for title, frame, category, metrics in datasets:
        fig, ax = plt.subplots(figsize=(8, 3.5))
        plot_data = frame.copy()
        if category == "일자":
            plot_data[category] = pd.to_datetime(plot_data[category]).dt.strftime("%m-%d")
        plot_data = plot_data.sort_values(category)
        if len(metrics) == 2:
            positions = range(len(plot_data))
            width = 0.38
            ax.bar([x - width / 2 for x in positions], plot_data[metrics[0]], width, label=metrics[0], color="#5B9BD5")
            ax.bar([x + width / 2 for x in positions], plot_data[metrics[1]], width, label=metrics[1], color="#ED7D31")
            ax.legend()
        else:
            ax.bar(plot_data[category].astype(str), plot_data[metrics[0]], color="#4472C4")
        ax.set_title(title)
        ax.set_ylabel("수량 / 비율 / 분")
        ax.tick_params(axis="x", labelrotation=25)
        fig.tight_layout()
        image = BytesIO()
        fig.savefig(image, format="png", dpi=150)
        plt.close(fig)
        image.seek(0)
        charts.append((title, image))
    return charts


def _format_number(value: float) -> str:
    return f"{value:,.2f}" if isinstance(value, float) and not value.is_integer() else f"{value:,.0f}"


def _set_cell_shading(cell: Any, color: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color)
    cell._tc.get_or_add_tcPr().append(shading)


def _add_table(document: Any, frame: pd.DataFrame, percentage_format: bool = True) -> None:
    from docx.shared import Pt

    if frame.empty:
        document.add_paragraph("해당 항목이 없습니다.")
        return
    table = document.add_table(rows=1, cols=len(frame.columns))
    table.style = "Light Shading Accent 1"
    for index, name in enumerate(frame.columns):
        table.rows[0].cells[index].text = str(name)
    for _, row in frame.iterrows():
        cells = table.add_row().cells
        for index, value in enumerate(row):
            if pd.isna(value):
                text = ""
            elif isinstance(value, (float, int)):
                text = _format_number(float(value))
                if percentage_format and str(frame.columns[index]).endswith("(%)"):
                    text += "%"
            elif isinstance(value, (pd.Timestamp, datetime)):
                text = value.strftime("%Y-%m-%d")
            else:
                text = str(value)
            cells[index].text = text
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(8)


def _load_template(template_path: Path):
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    if not template_path.exists():
        template_path.parent.mkdir(parents=True, exist_ok=True)
        document = Document()
        section = document.sections[0]
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        normal = document.styles["Normal"]
        normal.font.name = "맑은 고딕"
        normal.font.size = Pt(9)
        normal._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
        title = document.add_heading("생산실적 분석 보고서", 0)
        title.style.font.color.rgb = RGBColor(31, 78, 121)
        document.add_paragraph("회사 표준 업무 보고 양식 | 생산관리")
        document.add_paragraph("작성일: {{CREATED_AT}}")
        document.add_paragraph("분석 대상 기간: {{PERIOD}}")
        document.add_page_break()
        document.add_paragraph("{{REPORT_CONTENT}}")
        footer = section.footer.paragraphs[0]
        footer.text = "사내 업무 자료 | 생산실적 자동 분석"
        document.save(template_path)
    return Document(str(template_path))


def build_word_report(
    result: dict[str, Any],
    issues: pd.DataFrame,
    file_status: pd.DataFrame,
    template_path: Path,
) -> bytes:
    from docx.shared import Inches

    document = _load_template(template_path)
    period = result["period"]
    replacements = {
        "{{CREATED_AT}}": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "{{PERIOD}}": f"{period[0]:%Y-%m-%d} ~ {period[1]:%Y-%m-%d}",
    }
    for paragraph in document.paragraphs:
        for token, value in replacements.items():
            if token in paragraph.text:
                paragraph.text = paragraph.text.replace(token, value)
    for paragraph in list(document.paragraphs):
        if "{{REPORT_CONTENT}}" in paragraph.text:
            paragraph._element.getparent().remove(paragraph._element)

    document.add_heading("1. 분석 개요", level=1)
    document.add_paragraph(
        f"분석 기간은 {period[0]:%Y-%m-%d}부터 {period[1]:%Y-%m-%d}까지이며, "
        f"필터 적용 후 {len(result['data']):,}개 행을 기준으로 집계했습니다. "
        f"달성률 목표 {result['thresholds']['achievement_target']:.1f}%, "
        f"불량률 허용 기준 {result['thresholds']['defect_limit']:.2f}%를 적용했습니다."
    )
    document.add_heading("2. 종합 생산실적", level=1)
    document.add_paragraph(
        f"계획수량 {_format_number(result['kpis']['계획수량'])}, "
        f"생산수량 {_format_number(result['kpis']['생산수량'])}, "
        f"양품수량 {_format_number(result['kpis']['양품수량'])}, "
        f"누적 설비 정지시간 {_format_number(result['kpis']['정지시간(분)'])}분입니다."
    )
    document.add_heading("3. 주요 KPI 요약", level=1)
    kpi_frame = pd.DataFrame([{"지표": key, "값": value} for key, value in result["kpis"].items()])
    _add_table(document, kpi_frame)
    document.add_heading("4. 생산라인별 실적 분석", level=1)
    _add_table(document, result["by_line"])
    document.add_heading("5. 제품별 실적 분석", level=1)
    _add_table(document, result["by_product"])
    document.add_heading("6. 날짜별 실적 및 정지시간 분석", level=1)
    _add_table(document, result["by_date"])
    document.add_heading("7. 주요 시각화", level=1)
    for title, image in _make_charts(result):
        document.add_paragraph(title)
        document.add_picture(image, width=Inches(6.2))
    document.add_heading("8. 주요 문제점 및 확인 사항", level=1)
    if issues.empty:
        document.add_paragraph("원본 데이터에서 검출된 오류 또는 중복 항목이 없습니다.")
    else:
        document.add_paragraph(f"전체 데이터 검증 중 {len(issues):,}건의 확인 항목이 발견되었습니다.")
        _add_table(document, issues.head(30))
    if not result["below_target"].empty:
        document.add_paragraph("목표 달성률 미달 라인")
        _add_table(document, result["below_target"][["생산라인", "계획수량", "생산수량", "달성률(%)"]])
    if not result["over_defects"].empty:
        document.add_paragraph("허용 불량률 초과 라인")
        _add_table(document, result["over_defects"][["생산라인", "생산수량", "불량수량", "불량률(%)"]])
    if not result["product_over_defects"].empty:
        document.add_paragraph("허용 불량률 초과 제품")
        _add_table(document, result["product_over_defects"][["품목", "생산수량", "불량수량", "불량률(%)"]])
    document.add_heading("9. 종합 분석 의견", level=1)
    for comment in result["comments"]:
        document.add_paragraph(comment, style="List Bullet")
    document.add_heading("10. 개선방안 및 후속 조치", level=1)
    for action in result["actions"]:
        document.add_paragraph(action, style="List Number")
    if not file_status.empty:
        document.add_heading("부록. 입력 파일 처리 결과", level=1)
        _add_table(document, file_status)
    output = BytesIO()
    document.save(output)
    return output.getvalue()


def build_excel_report(
    result: dict[str, Any],
    issues: pd.DataFrame,
    file_status: pd.DataFrame,
) -> bytes:
    return _excel_bytes(result, issues, file_status)
