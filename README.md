# 생산실적 분석 및 업무 보고서 자동화

Python 3.13, Streamlit, pandas, openpyxl, python-docx, Plotly로 만든 한국어 생산실적 분석 도구입니다. 생성형 AI API·키, OCR, 외부 DB를 사용하지 않습니다.

## 입력 데이터 구조

필수 열은 `일자`, `생산라인`, `품목`, `계획수량`, `생산수량`, `불량수량`, `정지시간(분)`입니다. 일부 흔한 변형 열 이름(날짜/생산일자, 라인, 제품명, 실적수량 등)도 인식합니다. 첫 행은 머리글이어야 하고 날짜와 수량 데이터가 들어 있어야 합니다. `.xlsx`와 `.xlsm` 파일을 읽습니다. Excel 통합문서 구조를 직접 검사하고 열을 매핑하며, 열 누락·잘못된 날짜/수량·빈 값·음수·불량이 생산보다 큰 행·중복 의심 행을 검증합니다. 중복 기본 처리는 모든 필수 열이 같은 행 중 첫 행 유지입니다.

**첨부 파일 확인 결과:** 개발 작업 폴더에서 첨부 엑셀을 찾지 못했습니다. 제공 데이터의 실제 열/값으로 한 실행 테스트는 아직 수행할 수 없어, `examples/실습용_생산실적.xlsx`를 포함했습니다.

## 폴더 구성

```text
manufacturing_ax/
├── app.py                 # Streamlit 웹앱
├── report_engine.py       # 검증, 계산, Word/Excel 생성
├── batch.py               # 폴더 일괄 실행
├── requirements.txt
├── README.md
├── run_local.bat
├── run_batch.bat
├── input/                 # 분석할 파일
├── templates/             # Word 표준 양식
├── output/                # 실행 결과
└── examples/              # 실습 데이터와 예제 결과
```

## 초보자 실행 방법 (Windows)

1. Python 3.13 설치 시 `Add python.exe to PATH`를 선택합니다.
2. 이 폴더에서 `run_local.bat`을 더블클릭합니다. 최초 실행 시 가상환경을 만들고 라이브러리를 설치합니다.
3. 브라우저의 Streamlit 화면에서 `.xlsx` 파일을 하나 이상 올립니다. 필터와 기준을 정한 뒤 **현재 필터 조건으로 Word·Excel 보고서 생성**을 누릅니다.
4. 각 다운로드 버튼을 누릅니다. 로컬 폴더 탐색 모드를 켠 경우 파일은 `output/`에도 저장됩니다.

수동 설치/실행:

```powershell
cd manufacturing_ax
py -3.13 -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

PowerShell 실행 정책 때문에 활성화가 차단되면 가상환경을 활성화하지 않고 `.venv\Scripts\python.exe -m pip install -r requirements.txt`와 `.venv\Scripts\python.exe -m streamlit run app.py`를 실행할 수 있습니다.

## 폴더 일괄 처리

생산실적 엑셀 파일을 `input/`에 복사하고 `run_batch.bat`을 더블클릭합니다. 또는 가상환경에서 `python batch.py`를 실행합니다. Word와 Excel 결과는 매번 고유한 날짜·시각 파일명으로 `output/`에 생깁니다. 입력 오류는 콘솔에 원인과 함께 출력됩니다.

## GitHub 업로드

1. GitHub에서 빈 저장소를 만듭니다.
2. 이 폴더에서 다음 명령을 실행합니다.

```powershell
git init
git add .
git commit -m "생산실적 분석 자동화 앱"
git branch -M main
git remote add origin https://github.com/사용자명/저장소명.git
git push -u origin main
```

실제 생산 데이터와 생성 보고서는 `.gitignore`에서 제외됩니다. 공유 전에 민감정보가 들어간 예제 파일을 추가하지 않았는지 확인하세요.

## Streamlit Community Cloud 배포

1. GitHub 저장소에 코드를 push합니다.
2. Streamlit Community Cloud에서 저장소와 `app.py`를 선택해 배포합니다.
3. Cloud에서는 사용자의 PC 폴더를 읽을 수 없으므로 **파일 업로드** 기능을 사용합니다. 결과는 브라우저 다운로드로 받습니다. 로컬 경로 접근은 앱 프로세스가 실행되는 로컬 모드에서만 사용할 수 있습니다.

## 산출물과 계산 기준

- Word: 분석 개요, KPI, 라인/품목/날짜별 표, 의견, 후속 조치를 포함합니다. `templates/report_template.docx`의 기본 양식을 바탕으로 생성합니다.
- Excel: `종합 요약`, `통합 생산실적`, `생산라인별 분석`, `제품별 분석`, `날짜별 분석`, `이상 항목 및 검증` 6개 시트입니다.
- 달성률 = 생산수량 합계 ÷ 계획수량 합계 × 100, 불량률 = 불량수량 합계 ÷ 생산수량 합계 × 100, 양품수량 = 생산수량 − 불량수량입니다. 0 분모의 비율은 0으로 표시합니다.
- 웹 필터가 바뀌면 카드, 표, 차트, 자동 의견 및 생성 보고서 모두 같은 행 집합을 사용합니다.
- 보고서 제목/섹션에 회사 고유 양식을 적용하려면 `templates/report_template.docx`를 수정하면 됩니다. 템플릿 본문은 보존하고 분석 섹션을 뒤에 추가합니다.

## 검증 범위 및 제한

실제 첨부 데이터가 없어 그 데이터 기준 결과 대조는 수행하지 못했습니다. 실습 데이터에서 KPI 집계와 Word/Excel 생성을 확인할 수 있게 예제 파일을 포함합니다. 실행 전용 환경에서는 브라우저 상호작용 및 Streamlit Cloud 배포를 확인해야 합니다. `.xls` 구형 파일은 지원하지 않으므로 Excel에서 `.xlsx`로 저장하세요.
