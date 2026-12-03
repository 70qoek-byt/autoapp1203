from datetime import date, timedelta
from pathlib import Path
import pandas as pd
from report_engine import make_template, read_excel_file, validate_frames, analyze, create_docx, create_xlsx, create_charts

ROOT=Path(__file__).resolve().parent

def main():
    ex=ROOT/"examples"; ex.mkdir(exist_ok=True)
    rows=[]
    lines=["A라인","B라인","C라인"]; products=["제품-가","제품-나","제품-다"]
    for day in range(1,8):
        for i,line in enumerate(lines):
            plan=120+i*20
            actual=plan+(10 if i==0 else -8 if i==1 else 3)+(day%3)*2
            defect=(1+(day+i)%4) if i!=2 else (5+day%3)
            rows.append({"일자":date(2026,1,1)+timedelta(days=day-1),"생산라인":line,"품목":products[(day+i-1)%3],"계획수량":plan,"생산수량":actual,"불량수량":defect,"정지시간(분)":12+i*8+(day%4)*6})
    sample=ex/"실습용_생산실적.xlsx"
    pd.DataFrame(rows).to_excel(sample,index=False,sheet_name="생산실적")
    template=ROOT/"templates"/"report_template.docx"; make_template(template)
    loaded=validate_frames([(sample.name,read_excel_file(sample,sample.name))])
    result=analyze(loaded.data)
    charts=create_charts(result,ex)
    create_docx(result,ex,template,charts)
    create_xlsx(result,loaded,ex)
    print("실습 데이터 및 결과 생성 완료")
    print(f"입력 {sample}; 행 {len(loaded.data)}; KPI {result['kpi']}")

if __name__=="__main__": main()
