from __future__ import annotations

import argparse
from pathlib import Path
import sys

from report_engine import (
    DataValidationError,
    analyze,
    build_excel_report,
    build_word_report,
    load_workbooks,
    unique_output_path,
)


ROOT = Path(__file__).resolve().parent


def run_batch(input_dir: Path, output_dir: Path, template_path: Path) -> tuple[Path, Path]:
    if not input_dir.exists() or not input_dir.is_dir():
        raise FileNotFoundError(f"입력 폴더를 찾을 수 없습니다: {input_dir}")
    paths = sorted(
        path for path in input_dir.iterdir()
        if path.is_file() and path.suffix.lower() in {".xlsx", ".xls", ".xlsm"}
    )
    if not paths:
        raise DataValidationError(f"입력 폴더에 Excel 파일이 없습니다: {input_dir}")

    print(f"입력 파일 {len(paths)}개를 처리합니다.")
    for path in paths:
        print(f" - {path.name}")
    data, issues, file_status = load_workbooks((path.name, path) for path in paths)
    result = analyze(data)
    word_bytes = build_word_report(result, issues, file_status, template_path)
    excel_bytes = build_excel_report(result, issues, file_status)

    word_path = unique_output_path(output_dir, "생산실적_분석보고서", ".docx")
    excel_path = unique_output_path(output_dir, "생산실적_분석자료", ".xlsx")
    word_path.write_bytes(word_bytes)
    excel_path.write_bytes(excel_bytes)

    print(f"\n분석 완료: {len(data):,}개 행")
    print(f"달성률: {result['kpis']['달성률(%)']:.2f}%")
    print(f"불량률: {result['kpis']['불량률(%)']:.2f}%")
    print(f"검증 항목: {len(issues):,}건")
    print(f"Word 보고서: {word_path}")
    print(f"Excel 분석 자료: {excel_path}")
    return word_path, excel_path


def main() -> int:
    parser = argparse.ArgumentParser(description="생산실적 파일 통합 및 자동 보고서 생성")
    parser.add_argument("--input-dir", type=Path, default=ROOT / "input", help="입력 Excel 폴더")
    parser.add_argument("--output-dir", type=Path, default=ROOT / "output", help="결과 저장 폴더")
    parser.add_argument(
        "--template",
        type=Path,
        default=ROOT / "templates" / "report_template.docx",
        help="Word 보고서 양식 경로",
    )
    args = parser.parse_args()
    try:
        run_batch(args.input_dir, args.output_dir, args.template)
    except (DataValidationError, FileNotFoundError, PermissionError, OSError) as exc:
        print(f"처리 실패: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
