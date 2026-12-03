# 제조기업 생산실적 분석 및 업무 보고서 자동화

엑셀 생산실적 파일을 통합·검증하고 생산 KPI, 라인/제품/날짜 분석, 규칙 기반 분석 의견, Word 보고서와 Excel 분석 자료를 생성하는 한국어 Streamlit 앱입니다. 외부 데이터베이스, 유료 API, 생성형 AI, OCR은 사용하지 않습니다.

## 프로젝트 구성

```text
manufacturing_ax/
├── app.py
├── report_engine.py
├── batch.py
├── requirements.txt
├── README.md
├── run_local.bat
├── run_batch.bat
├── input/                    # 일괄 처리 입력 엑셀
├── templates/
│   └── report_template.docx  # Word 자리표시자 템플릿
├── output/                   # 생성 보고서
└── examples/                 # 실행 예제 데이터와 결과물
```

## 입력 엑셀 형식

각 `.xlsx` 또는 `.xlsm` 파일의 시트에는 아래 열이 필요합니다. 한 파일의 여러 시트도 읽습니다. 열 이름 앞뒤 공백을 정리하고 `날짜`, `라인`, `제품`, `실적수량` 등 흔한 한국어/영어 별칭을 인식합니다.

| 필수 열 | 내용 |
|---|---|
| 일자 | 날짜 또는 Excel 날짜 |
| 생산라인 | 생산라인명 |
| 품목 | 제품/품목명 |
| 계획수량 | 음수가 아닌 정수 |
| 생산수량 | 음수가 아닌 정수 |
| 불량수량 | 음수가 아니며 생산수량 이하 |
| 정지시간(분) | 음수가 아닌 정수 |

잘못된 행은 분석에서 제외하고 파일·시트·행·원인을 검증 결과에 남깁니다. 완전히 동일한 중복 행은 첫 행만 남깁니다. 일자·라인·품목 키만 같은 행은 정상적인 세부 실적일 수 있어 제거하지 않고 주의 항목으로 보고합니다. 여러 행의 비율을 평균내지 않으며 항상 합계 수량으로 비율을 계산합니다.

## Windows 로컬 설치 및 실행

1. [Python 3.13](https://www.python.org/downloads/)을 설치하고 설치 화면에서 **Add Python to PATH**를 선택합니다.
2. 명령 프롬프트에서 프로젝트 폴더로 이동합니다.
3. 아래 명령으로 가상환경과 라이브러리를 준비합니다.

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

PowerShell이 스크립트 실행을 막는 경우 현재 사용자에 대해서만 아래 명령을 실행한 뒤 다시 가상환경을 활성화합니다.

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

4. `input` 폴더에 입력 엑셀을 넣고 `run_local.bat`을 더블클릭하거나 아래 명령을 실행합니다.

```powershell
python -m streamlit run app.py
```

브라우저에서 열린 화면에 파일을 업로드하거나 로컬 입력 폴더를 지정합니다. 로컬 모드에서 보고서 생성 시 `output` 폴더에도 자동 저장됩니다. 웹 화면에서 파일을 여러 개 업로드할 수 있고, 날짜·라인·제품·기준을 바꾸면 모든 KPI, 차트, 분석 의견, 내려받을 보고서에 같은 선택 조건이 적용됩니다.

## 폴더 일괄 처리

`input` 폴더의 Excel 파일을 모두 처리하려면 `run_batch.bat`을 더블클릭하거나 다음을 실행합니다.

```powershell
python batch.py
```

다른 경로나 기준은 인수로 지정할 수 있습니다.

```powershell
python batch.py --input "D:\생산실적" --output "D:\보고서" --attainment-target 95 --defect-limit 2
```

완료된 Word/Excel 파일명에는 마이크로초 단위 시각이 붙고, 기존 파일이 있으면 추가 번호를 붙여 덮어쓰지 않습니다. 템플릿은 `templates/report_template.docx`에서 읽습니다.

## Word 템플릿

`templates/report_template.docx`는 기본 기업 보고서 양식이며, 아래 문단 자리표시자를 사용합니다. 문단에 자리표시자만 단독으로 놓으면 보고서 생성 시 해당 위치에 텍스트, 표 또는 그래프를 삽입합니다.

`{{TITLE}}`, `{{GENERATED}}`, `{{PERIOD}}`, `{{OVERVIEW}}`, `{{TOTAL_COMMENT}}`, `{{KPI_TABLE}}`, `{{LINE_TABLE}}`, `{{PRODUCT_TABLE}}`, `{{ISSUE_TABLE}}`, `{{OPINIONS}}`, `{{CHART_DAILY}}`, `{{CHART_LINES}}`, `{{CHART_PRODUCTS}}`

템플릿의 회사명/로고/머리말 등은 Word에서 편집할 수 있습니다. 템플릿을 찾지 못하면 기본 문서로 생성합니다.

## 계산과 분석 기준

- 생산 달성률 = 생산수량 합계 ÷ 계획수량 합계 × 100
- 불량률 = 불량수량 합계 ÷ 생산수량 합계 × 100
- 양품수량 = 생산수량 합계 - 불량수량 합계
- 분모가 0이면 해당 비율은 0%로 표시합니다.
- 분석 의견은 계산과 조건문만 사용하며 원인을 임의로 단정하지 않고 추가 확인 사항으로 안내합니다.

## GitHub에 올리기

Git 설치 후 프로젝트 폴더에서 다음을 실행합니다. `input` 실적 데이터와 `output` 결과물은 실수로 공유되지 않도록 Git에서 제외됩니다. 공개 저장소에 실데이터나 개인정보를 올리지 마세요.

```powershell
git init
git add .
git commit -m "Add manufacturing production analysis app"
git branch -M main
git remote add origin https://github.com/<사용자명>/<저장소명>.git
git push -u origin main
```

## Streamlit Community Cloud 배포

1. GitHub 저장소에 프로젝트를 push합니다.
2. Streamlit Community Cloud에서 **Create app**을 누르고 저장소, 브랜치, `manufacturing_ax/app.py`를 선택합니다.
3. 앱 설정에서 `requirements.txt`를 사용해 배포합니다.
4. 클라우드에서는 사용자 PC 폴더를 직접 읽을 수 없으므로 앱 화면에 엑셀 파일을 업로드해 사용합니다. Streamlit Cloud 런타임에서 로컬 디렉터리 탐색을 노출하지 않도록 `IS_STREAMLIT_CLOUD=true` 환경변수를 설정합니다.
5. 클라우드에서 생성한 파일은 다운로드 버튼으로 내려받습니다. 런타임의 임시 파일 시스템은 영구 보관 장소가 아닙니다.

## 테스트

```powershell
pytest -q
```

현재 `examples`에는 개발 검증용 실습 엑셀과 생성된 Word/Excel 결과 예제가 포함됩니다. 실제 업무 투입 전 회사 표준 양식과 허용 기준, 데이터 열 별칭을 확인하세요.
