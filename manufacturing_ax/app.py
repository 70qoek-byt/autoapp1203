from __future__ import annotations
from pathlib import Path
import tempfile
import pandas as pd
import streamlit as st
import plotly.express as px
from report_engine import (REQUIRED, DataValidationError, read_excel_file, validate_frames, analyze, create_docx, create_xlsx, make_template, create_charts)

ROOT = Path(__file__).resolve().parent
st.set_page_config(page_title="생산실적 업무자동화", page_icon="🏭", layout="wide")
st.markdown("""<style>
.stApp{background:#f4f7fb}.block-container{padding-top:1.5rem;max-width:1500px}
[data-testid="stMetric"]{background:white;border:1px solid #e3eaf3;padding:16px;border-radius:12px;box-shadow:0 2px 10px #17365d0d}
h1,h2,h3{color:#17365d}
</style>""",unsafe_allow_html=True)
st.title("🏭 생산실적 분석 및 업무 보고서 자동화")
st.caption("엑셀 통합 · 기준 검증 · 생산 분석 · Word/Excel 보고서 생성")

local_mode = st.sidebar.toggle("로컬 폴더 자동 탐색", value=False, help="로컬 실행에서만 켜세요. Cloud에서는 업로드를 사용합니다.")
uploaded = st.sidebar.file_uploader("분석할 엑셀 파일 (여러 개 선택 가능)", type=["xlsx","xlsm"], accept_multiple_files=True)
folder = None
if local_mode:
    st.sidebar.info("폴더 경로는 서버에서 실행되는 로컬 모드에서만 접근합니다.")
    folder = st.sidebar.text_input("분석 대상 폴더 경로", str(ROOT / "input"))
target = st.sidebar.number_input("생산 달성률 목표 (%)", min_value=0.0, value=100.0, step=1.0)
defect = st.sidebar.number_input("허용 불량률 (%)", min_value=0.0, value=2.0, step=0.1)
policy = st.sidebar.selectbox("중복 데이터 처리", ["첫 행 유지하고 제거", "모두 유지", "중복 시 오류"], index=0)
if uploaded:
    start = pd.Timestamp("2000-01-01").date(); end = pd.Timestamp("2100-01-01").date()
else:
    start, end = None, None
try:
    frames=[]; file_names=[]
    if uploaded:
        for f in uploaded:
            frames.append((f.name,read_excel_file(f,f.name))); file_names.append(f.name)
    elif local_mode and folder:
        p=Path(folder).expanduser()
        if p.exists() and p.is_dir():
            for f in sorted(list(p.glob("*.xlsx"))+list(p.glob("*.xlsm"))):
                if not f.name.startswith("~$"):
                    frames.append((f.name,read_excel_file(f,f.name))); file_names.append(f.name)
    if not frames:
        st.info("왼쪽에서 엑셀 파일을 업로드하거나 로컬 폴더 탐색을 켜고 폴더 경로를 지정하세요. 필수 열: " + " · ".join(REQUIRED))
        st.stop()
    with st.spinner("데이터 파일을 통합하고 검증하는 중..."):
        loaded=validate_frames(frames, {"첫 행 유지하고 제거":"keep_first","모두 유지":"keep_all","중복 시 오류":"error"}[policy])
    if loaded.duplicate_count:
        st.warning(f"중복 의심 행 {loaded.duplicate_count}건을 발견했습니다. 설정에 따라 처리했습니다.")
    if loaded.issues.empty: st.success(f"{len(frames)}개 파일에서 유효 데이터 {len(loaded.data):,}행을 읽었습니다.")
    else: st.warning(f"검증 항목 {len(loaded.issues):,}건을 발견했습니다. 유효하지 않은 행은 집계에서 제외했습니다.")
    all_dates=pd.to_datetime(loaded.data["일자"])
    if all_dates.empty: st.error("유효한 날짜가 없어 분석할 수 없습니다."); st.stop()
    d1,d2=st.sidebar.date_input("분석 기간",value=(all_dates.min().date(),all_dates.max().date()),min_value=all_dates.min().date(),max_value=all_dates.max().date())
    line_options=sorted(loaded.data["생산라인"].dropna().unique().tolist()); product_options=sorted(loaded.data["품목"].dropna().unique().tolist())
    lines_sel=st.sidebar.multiselect("생산라인",line_options,default=line_options)
    products_sel=st.sidebar.multiselect("제품",product_options,default=product_options)
    filt=loaded.data[(loaded.data["일자"]>=d1)&(loaded.data["일자"]<=d2)&loaded.data["생산라인"].isin(lines_sel)&loaded.data["품목"].isin(products_sel)].copy()
    if filt.empty: st.warning("선택한 조건에 해당하는 데이터가 없습니다."); st.stop()
    result=analyze(filt,target,defect)
    st.subheader("주요 생산 KPI")
    k=result["kpi"]
    cards=[("계획 생산수량",k["계획수량"],"#,##0"),("실제 생산수량",k["생산수량"],"#,##0"),("생산 달성률",k["생산달성률(%)"],"%.1f%%"),("불량수량",k["불량수량"],"#,##0"),("불량률",k["불량률(%)"],"%.2f%%"),("양품수량",k["양품수량"],"#,##0"),("누적 정지시간 (분)",k["정지시간(분)"],"#,##0")]
    cols=st.columns(7)
    for col,(label,val,fmt) in zip(cols,cards): col.metric(label,format(val,fmt) if fmt.startswith("#") else fmt % val)
    st.divider()
    left,right=st.columns(2)
    with left:
        st.plotly_chart(px.line(result["daily"],x="일자",y=["계획수량","생산수량"],markers=True,title="일자별 계획 및 생산 실적"),use_container_width=True)
        st.plotly_chart(px.bar(result["products"],x="품목",y="생산수량",title="제품별 생산수량 비교",color="생산수량"),use_container_width=True)
        st.plotly_chart(px.bar(result["lines"],x="생산라인",y="정지시간(분)",title="생산라인별 설비 정지시간"),use_container_width=True)
    with right:
        st.plotly_chart(px.bar(result["lines"],x="생산라인",y=["계획수량","생산수량"],barmode="group",title="생산라인별 계획 대비 실적"),use_container_width=True)
        st.plotly_chart(px.bar(result["lines"],x="생산라인",y="불량률(%)",title="생산라인별 불량률",color="불량률(%)",color_continuous_scale="RdYlGn_r"),use_container_width=True)
        st.plotly_chart(px.bar(result["products"],x="품목",y="불량률(%)",title="제품별 불량률",color="불량률(%)",color_continuous_scale="RdYlGn_r"),use_container_width=True)
    t1,t2,t3=st.tabs(["생산라인별 분석","제품별 분석","일자별 분석"])
    with t1: st.dataframe(result["lines"],use_container_width=True,hide_index=True)
    with t2: st.dataframe(result["products"],use_container_width=True,hide_index=True)
    with t3: st.dataframe(result["daily"],use_container_width=True,hide_index=True)
    st.subheader("자동 분석 의견")
    for note in result["notes"]: st.markdown(f"- {note}")
    st.subheader("데이터 검증 및 파일 목록")
    st.caption("분석 대상 파일: " + " · ".join(file_names))
    st.dataframe(loaded.issues if not loaded.issues.empty else pd.DataFrame([{"검증 결과":"오류 및 중복 의심 없음"}]),use_container_width=True,hide_index=True)
    st.dataframe(loaded.data.head(30),use_container_width=True,hide_index=True)
    st.subheader("보고서 생성 및 다운로드")
    if st.button("현재 필터 조건으로 Word·Excel 보고서 생성",type="primary"):
        with st.spinner("보고서와 분석 통합 문서를 생성하는 중..."):
            temp=Path(tempfile.mkdtemp(prefix="manufacturing_ax_"))
            template=ROOT/"templates"/"report_template.docx"
            if not template.exists(): make_template(template)
            charts=create_charts(result,temp)
            wp=create_docx(result,temp,template,charts); xp=create_xlsx(result,loaded,temp)
            st.session_state["generated"]=(wp.read_bytes(),xp.read_bytes(),wp.name,xp.name)
            if local_mode:
                out=ROOT/"output"; out.mkdir(exist_ok=True)
                (out/wp.name).write_bytes(wp.read_bytes()); (out/xp.name).write_bytes(xp.read_bytes())
                st.success(f"로컬 output 폴더에도 저장했습니다: {out}")
    if "generated" in st.session_state:
        wb,xb,wn,xn=st.session_state["generated"]
        a,b=st.columns(2)
        a.download_button("Word 보고서 다운로드",wb,file_name=wn,mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        b.download_button("Excel 분석 자료 다운로드",xb,file_name=xn,mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
except DataValidationError as exc:
    st.error(str(exc)); st.info("열 이름을 확인하고 날짜·수량 값의 누락 및 형식을 수정한 뒤 다시 업로드하세요.")
except Exception as exc:
    st.exception(exc)
