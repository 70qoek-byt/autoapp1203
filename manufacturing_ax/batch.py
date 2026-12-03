from pathlib import Path
from tempfile import TemporaryDirectory
import sys
from report_engine import DataValidationError, read_excel_file, validate_frames, analyze, create_docx, create_xlsx, make_template, create_charts

ROOT=Path(__file__).resolve().parent
INPUT=ROOT/"input"; OUTPUT=ROOT/"output"; TEMPLATE=ROOT/"templates"/"report_template.docx"

def main():
    INPUT.mkdir(exist_ok=True); OUTPUT.mkdir(exist_ok=True)
    files=sorted([*INPUT.glob("*.xlsx"),*INPUT.glob("*.xlsm")])
    files=[f for f in files if not f.name.startswith("~$") and OUTPUT not in f.parents]
    if not files:
        print(f"입력 파일이 없습니다. 생산실적 .xlsx 파일을 다음 폴더에 넣으세요: {INPUT}"); return 2
    try:
        frames=[]
        for f in files:
            print(f"읽는 중: {f.name}"); frames.append((f.name,read_excel_file(f,f.name)))
        loaded=validate_frames(frames)
        result=analyze(loaded.data)
        if not TEMPLATE.exists(): make_template(TEMPLATE)
        with TemporaryDirectory(prefix="manufacturing_ax_charts_") as chart_tmp:
            charts=create_charts(result,Path(chart_tmp))
            wp=create_docx(result,OUTPUT,TEMPLATE,charts)
        xp=create_xlsx(result,loaded,OUTPUT)
        print(f"통합 파일: {len(files)}개 / 유효 데이터: {len(loaded.data):,}행 / 중복 제거: {loaded.duplicate_count}건")
        print(f"검증 항목: {len(loaded.issues)}건")
        for note in result["notes"]: print(f"- {note}")
        print(f"Word: {wp}\nExcel: {xp}")
        return 0
    except DataValidationError as exc:
        print(f"데이터 오류: {exc}",file=sys.stderr); return 1
    except Exception as exc:
        print(f"처리 오류: {exc}",file=sys.stderr); return 1

if __name__=="__main__": raise SystemExit(main())
