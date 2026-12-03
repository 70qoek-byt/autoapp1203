# 설비 고장 분류 앱

Python 3.13과 Streamlit으로 로컬에서 실행하는 초보자용 앱입니다. 학습 결과는 참고용이며 실제 설비를 자동 제어하지 않습니다.

## Windows 11 / VS Code 실행

1. VS Code에서 이 폴더를 엽니다.
2. `터미널 > 새 터미널`을 선택합니다.
3. 가상 환경을 만들고 활성화합니다.

```powershell
py -3.13 -m venv .venv
.venv\Scripts\Activate.ps1
```

PowerShell이 스크립트 실행을 막으면 현재 사용자에 대해 `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`를 실행한 뒤 활성화 명령을 다시 실행합니다.

4. 필요한 패키지를 설치하고 앱을 시작합니다.

```powershell
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

브라우저에서 열린 주소(기본 `http://localhost:8501`)를 사용합니다. 기본 학습 CSV는 `data/설비_학습용.csv`입니다. 앱에서 CSV를 올리면 현재 실행 세션에서만 처리됩니다. 새 자료에는 정답 열이 없어 정확도 평가를 할 수 없습니다.

## 파일

- `app.py`: Streamlit 화면
- `model.py`: CSV 확인, 학습, 평가 및 예측 로직
- `data/`: 제공 자료(원본)
- `PRD.md`, `TASKS.md`, `STATUS.md`: 요구사항과 진행 기록
