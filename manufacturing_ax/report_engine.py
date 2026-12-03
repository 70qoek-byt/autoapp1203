"""Manufacturing production analysis and report generation utilities."""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
from typing import Iterable

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

REQUIRED = ["일자", "생산라인", "품목", "계획수량", "생산수량", "불량수량", "정지시간(분)"]
ALIASES = {
    "일자": ["일자", "날짜", "생산일", "생산일자", "date"],
    "생산라인": ["생산라인", "라인", "라인명", "공정라인", "line"],
    "품목": ["품목", "제품", "제품명", "품번", "품목명", "product"],
    "계획수량": ["계획수량", "생산계획", "계획", "목표수량", "plan_qty"],
    "생산수량": ["생산수량", "실적수량", "실제생산수량", "생산실적", "actual_qty"],
    "불량수량": ["불량수량", "불량", "불량품수량", "defect_qty"],
    "정지시간(분)": ["정지시간(분)", "정지시간", "비가동시간(분)", "설비정지시간", "정지시간(분) ", "downtime_min"],
}
NUMERIC = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]


class DataValidationError(ValueError):
    pass


@dataclass
class LoadResult:
    data: pd.DataFrame
    files: list[str]
    issues: pd.DataFrame
    duplicate_count: int


def _clean_col(value: object) -> str:
    return re.sub(r"\s+", "", str(value)).replace("(분)", "(분)").lower()


def read_excel_file(path_or_buffer, name: str = "파일") -> pd.DataFrame:
    try:
        raw = pd.read_excel(path_or_buffer, engine="openpyxl")
    except Exception as exc:
        raise DataValidationError(f"{name}: 엑셀을 읽을 수 없습니다. 파일 형식과 손상 여부를 확인하세요. ({exc})") from exc
    if raw.empty and len(raw.columns) == 0:
        raise DataValidationError(f"{name}: 데이터가 비어 있습니다.")
    lookup = {_clean_col(c): c for c in raw.columns}
    rename = {}
    missing = []
    for canonical, aliases in ALIASES.items():
        found = next((lookup.get(_clean_col(a)) for a in aliases if lookup.get(_clean_col(a)) is not None), None)
        if found is None:
            missing.append(canonical)
        else:
            rename[found] = canonical
    if missing:
        raise DataValidationError(f"{name}: 필수 열 누락 — {', '.join(missing)}. 필요한 열: {', '.join(REQUIRED)}")
    df = raw.rename(columns=rename)[REQUIRED].copy()
    df["_원본행"] = range(2, len(df) + 2)
    return df


def validate_frames(frames: Iterable[tuple[str, pd.DataFrame]], duplicate_policy: str = "keep_first") -> LoadResult:
    pieces, names, issues = [], [], []
    for name, frame in frames:
        df = frame.copy()
        names.append(name)
        if "_원본행" not in df.columns:
            df["_원본행"] = range(2, len(df) + 2)
        df["_원본파일"] = name
        pieces.append(df)
    if not pieces:
        raise DataValidationError("분석할 엑셀 파일이 없습니다.")
    data = pd.concat(pieces, ignore_index=True)
    for c in REQUIRED:
        if c not in data.columns:
            raise DataValidationError(f"필수 열 누락: {c}")
    data["일자"] = pd.to_datetime(data["일자"], errors="coerce").dt.date
    for c in ["생산라인", "품목"]:
        data[c] = data[c].astype("string").str.strip()
    for c in NUMERIC:
        data[c] = pd.to_numeric(data[c].astype("string").str.replace(",", "", regex=False), errors="coerce")
    def issue(mask, col, msg):
        for idx in data.index[mask.fillna(False)]:
            issues.append({"파일": data.at[idx, "_원본파일"], "원본행": data.at[idx, "_원본행"], "항목": col, "내용": msg})
    issue(data["일자"].isna(), "일자", "날짜 누락 또는 잘못된 날짜 형식")
    for c in ["생산라인", "품목"]:
        issue(data[c].isna() | (data[c].astype(str).str.strip() == ""), c, "필수 값 누락")
    for c in NUMERIC:
        issue(data[c].isna(), c, "숫자 누락 또는 숫자로 변환할 수 없는 값")
        issue(data[c] < 0, c, "음수 값")
    issue(data["불량수량"] > data["생산수량"], "불량수량", "불량수량이 생산수량보다 큼")
    key = REQUIRED
    dup = data.duplicated(key, keep=False)
    duplicate_count = int(data.duplicated(key, keep="first").sum())
    issue(dup, "중복", "동일한 생산실적 행 중복 의심")
    if duplicate_policy == "keep_first":
        data = data.drop_duplicates(key, keep="first")
    elif duplicate_policy == "error" and duplicate_count:
        raise DataValidationError(f"중복 생산실적 {duplicate_count}건이 발견되었습니다. 중복 처리 설정을 변경하세요.")
    data = data.dropna(subset=REQUIRED).copy()
    data = data[(data[NUMERIC] >= 0).all(axis=1) & (data["불량수량"] <= data["생산수량"])].copy()
    data["계획달성률(%)"] = safe_div(data["생산수량"], data["계획수량"])*100
    data["양품수량"] = data["생산수량"] - data["불량수량"]
    data["불량률(%)"] = safe_div(data["불량수량"], data["생산수량"])*100
    return LoadResult(data.reset_index(drop=True), names, pd.DataFrame(issues, columns=["파일", "원본행", "항목", "내용"]), duplicate_count)


def safe_div(numerator, denominator):
    if isinstance(numerator, pd.Series):
        return numerator.div(denominator.where(denominator != 0)).fillna(0)
    return 0 if denominator == 0 else numerator / denominator


def analyze(data: pd.DataFrame, target_attainment: float = 100.0, defect_limit: float = 2.0) -> dict:
    d = data.copy()
    sums = d[["계획수량", "생산수량", "불량수량", "정지시간(분)", "양품수량"]].sum()
    kpi = {"계획수량": float(sums["계획수량"]), "생산수량": float(sums["생산수량"]),
           "생산달성률(%)": float(safe_div(sums["생산수량"], sums["계획수량"])*100),
           "불량수량": float(sums["불량수량"]), "불량률(%)": float(safe_div(sums["불량수량"], sums["생산수량"])*100),
           "양품수량": float(sums["양품수량"]), "정지시간(분)": float(sums["정지시간(분)"])}
    def aggregate(by):
        g = d.groupby(by, dropna=False).agg(계획수량=("계획수량", "sum"), 생산수량=("생산수량", "sum"), 불량수량=("불량수량", "sum"), 양품수량=("양품수량", "sum"), **{"정지시간(분)": ("정지시간(분)", "sum")}).reset_index()
        g["생산달성률(%)"] = safe_div(g["생산수량"], g["계획수량"])*100
        g["불량률(%)"] = safe_div(g["불량수량"], g["생산수량"])*100
        g["목표달성"] = g["생산달성률(%)"] >= target_attainment
        g["불량률기준"] = g["불량률(%)"] <= defect_limit
        return g
    daily = aggregate("일자").sort_values("일자")
    lines, products = aggregate("생산라인"), aggregate("품목")
    notes = [f"분석 기간 총 {d['일자'].nunique()}일, {d['생산라인'].nunique()}개 라인, {d['품목'].nunique()}개 품목의 {len(d):,}건을 집계했습니다."]
    notes.append(f"전체 생산 달성률은 {kpi['생산달성률(%)']:.1f}%로 목표 {target_attainment:g}% {'달성' if kpi['생산달성률(%)'] >= target_attainment else '미달'}이며, 집계 기준 불량률은 {kpi['불량률(%)']:.2f}%로 허용 기준 {defect_limit:g}% {'이내' if kpi['불량률(%)'] <= defect_limit else '초과'}입니다.")
    if len(lines):
        best = lines.sort_values(["생산달성률(%)", "불량률(%)"], ascending=[False, True]).iloc[0]
        notes.append(f"생산 달성률이 가장 높은 라인은 {best['생산라인']}({best['생산달성률(%)']:.1f}%)입니다.")
        watch = lines[(lines["생산달성률(%)"] < target_attainment) | (lines["불량률(%)"] > defect_limit)]
        notes.append("집중 관리 대상: " + (", ".join(f"{r['생산라인']}(달성 {r['생산달성률(%)']:.1f}%, 불량 {r['불량률(%)']:.2f}%)" for _, r in watch.iterrows()) if len(watch) else "기준 미달 라인 없음") + ".")
    notes.append("수치만으로 원인을 단정할 수 없습니다. 기준 미달 날짜와 품목의 작업 조건, 설비 이력, 자재 및 검사 기록을 추가 확인하세요.")
    notes.append("후속 조치: 미달 라인별 일일 계획 대비 실적을 점검하고, 불량 상위 품목의 원인 확인 및 개선 후 효과를 다음 기간에 재측정하세요.")
    return {"kpi": kpi, "lines": lines, "products": products, "daily": daily, "notes": notes,
            "target_attainment": target_attainment, "defect_limit": defect_limit, "data": d}


def _timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S_%f")


def _table(doc, df: pd.DataFrame):
    if df.empty:
        doc.add_paragraph("해당 항목이 없습니다.")
        return
    t = doc.add_table(rows=1, cols=len(df.columns)); t.style = "Light Shading Accent 1"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, col in enumerate(df.columns):
        t.rows[0].cells[i].text = str(col)
    for _, row in df.iterrows():
        cells = t.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = "—" if pd.isna(value) else (value.strftime("%Y-%m-%d") if hasattr(value, "strftime") else f"{value:,.2f}" if isinstance(value, float) else str(value))


def _replace_tokens(doc, values: dict[str, str]):
    for paragraph in doc.paragraphs:
        original = paragraph.text
        updated = original
        for token, value in values.items():
            updated = updated.replace(token, value)
        if updated != original:
            paragraph.text = updated


def create_docx(result: dict, out_dir: Path, template_path: Path | None = None, chart_paths: list[Path] | None = None) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = Document(str(template_path)) if template_path and template_path.exists() else Document()
    sec = doc.sections[0]; sec.top_margin = Inches(.65); sec.bottom_margin = Inches(.65)
    style = doc.styles["Normal"]; style.font.name = "맑은 고딕"; style.font.size = Pt(9)
    style.font.color.rgb = RGBColor(45, 55, 70)
    title = doc.add_heading("생산실적 분석 및 업무 보고서", 0); title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    data = result["data"]
    dates = pd.to_datetime(data["일자"])
    _replace_tokens(doc, {"{{작성일}}": datetime.now().strftime("%Y-%m-%d"),
                          "{{분석기간}}": f"{dates.min():%Y-%m-%d} ~ {dates.max():%Y-%m-%d}",
                          "{{분석결과}}": " ".join(result["notes"])})
    doc.add_paragraph(f"작성일: {datetime.now():%Y-%m-%d}    분석 기간: {dates.min():%Y-%m-%d} ~ {dates.max():%Y-%m-%d}")
    doc.add_heading("1. 분석 개요", 1); doc.add_paragraph(f"분석 대상은 총 {len(data):,}건이며, {data['생산라인'].nunique()}개 생산라인과 {data['품목'].nunique()}개 품목입니다. 달성률과 불량률은 개별 비율 평균이 아닌 수량 합계 기준으로 계산했습니다.")
    doc.add_heading("2. 종합 생산실적 및 주요 KPI", 1)
    _table(doc, pd.DataFrame([result["kpi"]]))
    doc.add_heading("3. 생산라인별 실적 분석", 1); _table(doc, result["lines"].round(2))
    doc.add_heading("4. 제품별 실적 분석", 1); _table(doc, result["products"].round(2))
    doc.add_heading("5. 날짜별 생산실적", 1); _table(doc, result["daily"].round(2))
    if chart_paths:
        doc.add_heading("6. 주요 시각화", 1)
        for p in chart_paths:
            if p.exists(): doc.add_picture(str(p), width=Inches(6.2))
    doc.add_heading("7. 주요 문제점 및 확인 사항", 1)
    under = result["lines"][~result["lines"]["목표달성"]]
    over = result["lines"][~result["lines"]["불량률기준"]]
    doc.add_paragraph(f"목표 미달 라인: {', '.join(under['생산라인'].astype(str)) if len(under) else '없음'}; 불량률 기준 초과 라인: {', '.join(over['생산라인'].astype(str)) if len(over) else '없음'}.")
    doc.add_heading("8. 종합 분석 의견", 1)
    for note in result["notes"]: doc.add_paragraph(note, style="List Bullet")
    doc.add_heading("9. 개선방안 및 후속 조치", 1)
    doc.add_paragraph("1) 생산계획 미달 라인의 일자·품목별 계획 대비 실적과 교대별 기록을 확인합니다.\n2) 불량률 기준 초과 품목을 우선 선정해 검사·공정·자재 이력을 확인하고 원인을 검증합니다.\n3) 설비 정지시간이 큰 라인의 정지 코드와 정비 이력을 대조합니다.\n4) 조치 담당자와 완료 예정일을 지정하고 다음 분석 기간에 개선 효과를 재측정합니다.")
    path = out_dir / f"생산실적_분석보고서_{_timestamp()}.docx"; doc.save(path); return path


def create_charts(result: dict, out_dir: Path) -> list[Path]:
    """Render compact Korean report charts as PNG files for Word embedding."""
    out_dir.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.family"] = ["Malgun Gothic", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    paths=[]
    daily=result["daily"]
    fig,ax=plt.subplots(figsize=(9,3.5)); x=range(len(daily))
    ax.plot(x,daily["계획수량"],marker="o",label="계획수량",color="#7895b2")
    ax.plot(x,daily["생산수량"],marker="o",label="생산수량",color="#1b6ca8")
    ax.set_xticks(list(x),[str(v) for v in daily["일자"]],rotation=30,ha="right"); ax.set_title("일자별 계획 및 생산 실적"); ax.legend(); ax.grid(axis="y",alpha=.2); fig.tight_layout()
    p=out_dir/"chart_daily.png"; fig.savefig(p,dpi=150); plt.close(fig); paths.append(p)
    lines=result["lines"]
    fig,ax=plt.subplots(figsize=(9,3.5)); x=range(len(lines)); w=.38
    ax.bar([i-w/2 for i in x],lines["계획수량"],w,label="계획수량",color="#9bb7d4")
    ax.bar([i+w/2 for i in x],lines["생산수량"],w,label="생산수량",color="#286f9e")
    ax.set_xticks(list(x),lines["생산라인"].astype(str)); ax.set_title("생산라인별 계획 대비 실적"); ax.legend(); ax.grid(axis="y",alpha=.2); fig.tight_layout()
    p=out_dir/"chart_lines.png"; fig.savefig(p,dpi=150); plt.close(fig); paths.append(p)
    fig,ax=plt.subplots(figsize=(9,3.5)); ax.bar(lines["생산라인"].astype(str),lines["불량률(%)"],color="#d88361")
    ax.axhline(result["defect_limit"],color="#a33",linestyle="--",label=f"허용 기준 {result['defect_limit']:g}%")
    ax.set_title("생산라인별 불량률"); ax.set_ylabel("불량률 (%)"); ax.legend(); ax.grid(axis="y",alpha=.2); fig.tight_layout()
    p=out_dir/"chart_defects.png"; fig.savefig(p,dpi=150); plt.close(fig); paths.append(p)
    return paths


def create_xlsx(result: dict, load: LoadResult, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = Workbook(); wb.remove(wb.active)
    navy, blue, pale, red = "17365D", "D9EAF7", "FFF2CC", "FCE4D6"
    def sheet(name, df, title=None):
        ws = wb.create_sheet(name); ws.append([title or name]); ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1,len(df.columns)))
        ws["A1"].font = Font(name="맑은 고딕", size=15, bold=True, color="FFFFFF"); ws["A1"].fill = PatternFill("solid", fgColor=navy)
        ws.append(list(df.columns))
        for row in df.itertuples(index=False, name=None): ws.append([None if pd.isna(v) else (v.isoformat() if hasattr(v,"isoformat") else v.item() if hasattr(v,"item") else v) for v in row])
        ws.freeze_panes="A3"; ws.auto_filter.ref=ws.dimensions
        for cell in ws[2]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="4472C4"); cell.alignment=Alignment(horizontal="center")
        for col in ws.columns:
            letter=get_column_letter(col[0].column); width=min(38,max(12,max((len(str(c.value or "")) for c in col),default=10)+2)); ws.column_dimensions[letter].width=width
        return ws
    kpi = pd.DataFrame({"지표":list(result["kpi"].keys()),"값":list(result["kpi"].values())})
    ws=sheet("종합 요약",kpi,"생산실적 분석 종합 요약")
    ws.append(["목표 달성률(%)",result["target_attainment"]]); ws.append(["허용 불량률(%)",result["defect_limit"]])
    sheet("통합 생산실적",result["data"][REQUIRED+ ["양품수량","계획달성률(%)","불량률(%)"]])
    for name, key, col in [("생산라인별 분석","lines","생산라인"),("제품별 분석","products","품목"),("날짜별 분석","daily","일자")]:
        s=sheet(name,result[key]);
        for row in range(3,s.max_row+1):
            if s.cell(row, s.max_column-1).value is False or s.cell(row, s.max_column).value is False:
                for c in s[row]: c.fill=PatternFill("solid",fgColor=pale)
    issues=load.issues.copy()
    if issues.empty: issues=pd.DataFrame([{"파일":"—","원본행":"—","항목":"검증","내용":"발견된 오류 및 중복 의심 없음"}])
    sheet("이상 항목 및 검증",issues)
    path=out_dir/f"생산실적_분석자료_{_timestamp()}.xlsx"; wb.save(path); return path


def make_template(path: Path):
    path.parent.mkdir(parents=True,exist_ok=True); doc=Document(); doc.add_heading("[회사명] 생산실적 분석 보고서",0)
    doc.add_paragraph("작성일: {{작성일}}    분석 기간: {{분석기간}}")
    doc.add_paragraph("표준 보고서 양식입니다. 본 시스템은 기본 서식과 제목을 유지해 분석 섹션을 뒤에 채워 생성합니다.")
    doc.add_heading("분석 결과",1); doc.add_paragraph("{{분석결과}}")
    doc.save(path)

