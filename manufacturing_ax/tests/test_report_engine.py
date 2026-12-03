from io import BytesIO
from pathlib import Path

import pandas as pd
from docx import Document
from openpyxl import load_workbook

from report_engine import analyze, filter_data, generate_reports, load_and_validate


def sample_frame() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {"일자": "2026-01-01", "생산라인": "A라인", "품목": "제품1", "계획수량": 100, "생산수량": 90, "불량수량": 3, "정지시간(분)": 5},
            {"일자": "2026-01-01", "생산라인": "B라인", "품목": "제품2", "계획수량": 300, "생산수량": 330, "불량수량": 9, "정지시간(분)": 15},
        ]
    )


def test_aggregate_rates_use_summed_quantities_and_zero_denominators():
    result = analyze(sample_frame())
    assert result["kpi"]["달성률(%)"] == 105.0
    assert result["kpi"]["불량률(%)"] == 3.0
    assert result["kpi"]["양품수량"] == 408
    zero = analyze(pd.DataFrame(columns=sample_frame().columns))
    assert zero["kpi"]["달성률(%)"] == 0
    assert zero["kpi"]["불량률(%)"] == 0


def test_filter_changes_analysis_scope():
    frame = sample_frame()
    chosen = filter_data(frame, "2026-01-01", "2026-01-01", ["A라인"], ["제품1"])
    result = analyze(chosen, attainment_target=90, defect_limit=4)
    assert result["kpi"]["계획수량"] == 100
    assert result["kpi"]["생산수량"] == 90
    assert result["lines"].iloc[0]["생산라인"] == "A라인"


def test_validation_detects_missing_columns_invalid_rows_and_exact_duplicates():
    frame = sample_frame()
    invalid = pd.DataFrame(
        [
            {"일자": "2026-01-02", "생산라인": "A", "품목": "X", "계획수량": 10, "생산수량": 5, "불량수량": 6, "정지시간(분)": 0},
            {"일자": "2026-01-02", "생산라인": "A", "품목": "Y", "계획수량": -2, "생산수량": 5, "불량수량": 0, "정지시간(분)": 0},
        ]
    )
    def excel_bytes(table: pd.DataFrame) -> BytesIO:
        file = BytesIO()
        with pd.ExcelWriter(file, engine="openpyxl") as writer:
            table.to_excel(writer, index=False)
        file.seek(0)
        file.name = "test.xlsx"
        return file

    result = load_and_validate([excel_bytes(pd.concat([frame, frame.iloc[[0]], invalid]))])
    assert len(result.data) == 2
    assert result.duplicates_removed == 1
    assert (result.issues["구분"] == "오류").sum() == 2
    missing = load_and_validate([excel_bytes(pd.DataFrame({"일자": ["2026-01-01"]}))])
    assert missing.data.empty
    assert "필수 열 누락" in missing.issues.iloc[0]["내용"]


def test_word_and_excel_outputs_open_successfully(tmp_path: Path):
    template = tmp_path / "template.docx"
    doc = Document()
    for marker in ["{{TITLE}}", "{{GENERATED}}", "{{PERIOD}}", "{{OVERVIEW}}", "{{TOTAL_COMMENT}}", "{{KPI_TABLE}}", "{{LINE_TABLE}}", "{{PRODUCT_TABLE}}", "{{ISSUE_TABLE}}", "{{OPINIONS}}", "{{CHART_DAILY}}", "{{CHART_LINES}}", "{{CHART_PRODUCTS}}"]:
        doc.add_paragraph(marker)
    doc.save(template)
    frame = sample_frame()
    analysis = analyze(frame)
    word, excel = generate_reports(frame, analysis, pd.DataFrame(), template)
    word_doc = Document(BytesIO(word))
    assert any("생산실적 분석 보고서" in paragraph.text for paragraph in word_doc.paragraphs)
    assert len(word_doc.tables) >= 3
    book = load_workbook(BytesIO(excel), read_only=True)
    assert book.sheetnames == ["종합 요약", "통합 생산실적", "생산라인별 분석", "제품별 분석", "날짜별 분석", "이상 항목 및 데이터 검증 결과"]
