# Origin Plot Assistant v0.7 — Lithium Orbit

**AI-powered Battery Data Visualization & Electrochemical Analysis**

배터리 시험기의 Excel 데이터를 연구자가 직접 코딩하지 않고 그래프로 변환하고, 전압 이상 거동 및 전기화학 지표를 분석하는 데스크톱 도구입니다. OriginPro가 설치되어 있으면 원본 XY 데이터를 독립 곡선으로 전송하고, Gemini API를 선택적으로 이용하여 분석 결과를 간단히 해석할 수 있습니다.

![실제 v0.7 Preview — 합성 데이터](screenshots/preview.png)

> 초연결디지털시대 화학공학기술 2026 코드 과제용. 제공된 예제는 모두 합성 데이터입니다. 실제 실험 결과가 아니며 단락 확정용 프로그램이 아닙니다.

## 실행 방법

### A. Windows 자동 설치 (추천)

1. 이 저장소의 **Code → Download ZIP**을 눌러 다운로드하고 전체 압축을 해제합니다.
2. Python 3.12(64비트 권장)가 없는 경우 [Python 공식 사이트](https://www.python.org/downloads/)에서 설치합니다. 이미 Python 3.10~3.12가 있다면 우선 그대로 사용하세요. 설치 시 Python Launcher 또는 PATH 옵션을 켜세요.
3. 기존 Origin Plot Assistant를 종료한 후, 압축을 푼 폴더에서 `Install.vbs`를 더블클릭합니다. 인터넷 연결은 Python 라이브러리 설치에 필요합니다. 관리자 권한은 기본적으로 필요하지 않습니다.
4. 바탕화면/시작 메뉴의 **Origin Plot Assistant v0.7** 아이콘으로 실행합니다. `예제 열기`를 누르면 예제 데이터가 자동으로 열리고 Preview를 생성합니다.

설치 위치: `%LOCALAPPDATA%\OriginPlotAssistant\v07`. 이전 버전 설치본은 유지됩니다. `Build_EXE.vbs`는 설치 후 본인 PC에서 EXE를 만드는 선택 기능입니다. ZIP에 미리 빌드된 EXE는 없습니다.

### B. 직접 실행 (설치 스크립트 없이)

Windows PowerShell 또는 터미널에서 압축 해제한 소스 폴더를 열고 아래 명령을 실행합니다. Windows에서는 `python` 대신 `py -3.12`를 사용할 수 있습니다.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

Linux/macOS의 Tk GUI가 설치된 환경에서는 `python3 -m venv .venv`, `.venv/bin/python -m pip install -r requirements.txt`, `.venv/bin/python app.py`로 Preview를 시도할 수 있습니다. Linux의 경우 배포판에 맞는 python3-tk가 별도로 필요할 수 있습니다. macOS 실기 미검증. Origin COM은 Windows 전용입니다.

### C. 연구 데이터 사용

- `1 데이터`: .xlsx/.xlsm 파일, 시트, 헤더, X/Y 선택. 시간 열(s/min/ms/h)이 인식되면 h 변환을 제안/적용하며, 용량 열이 존재할 경우 용량을 우선 X로 선택합니다. 열과 단위 확인 필수.
- `2 Figure`: 연속, X 감소, 전류 부호 분리 / 축 범위 / Line, Scatter 선택. 용량 초기화 연결 오류 방지에는 X 감소 또는 전류 방향 분리를 사용합니다.
- `3 비교`: 각 파일/시트의 축, 전류/전압 분석 열을 지정한 후 `현재 설정 추가`. 시료를 선택하고 `선택 시료 스타일 / 범례 이름 편집`으로 이름·색상·굵기 변경. 서로 다른 파일 또는 한 파일 내 서로 다른 시트 지원. 공통 축 단위와 시험 조건 확인.
- `4 분석`: 시험 유형, 단위, 전압/전류/Cycle 열 확인 후 분석 체크. 미리보기는 원본을 바꾸지 않으며 필터는 표시/전송에만 적용됩니다. Short 의심 및 분석 수치의 의미는 [상세 분석 기준](docs/ANALYSIS_GUIDE.md) 참고.
- Origin이 없는 경우에도 **미리보기, PNG 저장, 비교, Short 의심 탐색, Cycle 필터, 정량 분석, AI 진단용 요약 복사**를 사용할 수 있습니다. Gemini 역시 선택 사항입니다.

### D. OriginPro 9.0 연동 (선택)

1. 라이선스가 있는 Windows OriginPro 9.0을 실행합니다. 새 프로젝트에서 시작하는 것을 권장합니다.
2. 용량 곡선의 경우 `전류 방향으로 분리` 등으로 각 구간을 분리한 뒤 `Origin으로 Plot`을 클릭합니다. 기존 데이터와 원본 Excel을 덮어쓰지 않습니다. 최대 500개 독립 곡선을 한 번에 보낼 수 있습니다.
3. v0.7 기본값은 시료별 그룹화 ON + 범례 ON. `layer -g BeginIndex EndIndex`로 연속된 각 시료의 곡선 범위를 따로 묶고, 고정 색상과 선 굵기 명령을 전송합니다. 범례는 대표 곡선의 `\l(n)`을 사용하며 한 시료당 한 줄, 오른쪽 상단에 배치하도록 명령합니다. 같은 이름의 시료도 그룹 ID는 서로 다릅니다. 한 곡선짜리 시료는 독립 plot입니다.
4. Origin에서 곡선을 한 번 클릭하여 해당 그룹만 선택되는지, 범례 선 색상이 연동되는지 확인합니다. **실제 OriginPro 9.0의 그룹/서식 적용은 Windows 실기 검증 필요**: 현재 COM 호출 순서와 범위, 수치 전송, 범례 문자열은 모의 테스트했습니다. Origin 버전/서비스 릴리스/템플릿에 따라 그룹 색상 증가가 유지되면 Plot Details → Group → Dependent, Line Color Increment=None, Line Style=None을 한 번 지정하세요. Grouping 실패 시 Graph → Layer Contents에서 시료 범위만 선택해 Group, 범례는 Ctrl+L 후 `\l(1) Sample A` 등으로 편집 가능합니다. 로그 버튼으로 실패 명령을 확인하세요. 그룹화 후 plot 개수 확인은 그룹 상태 자체를 검증하는 것은 아닙니다.
5. Origin에서 File → Save Project As로 저장합니다. 분석 마커/요약은 Preview/PNG 전용입니다. Origin에서는 독립 XY 곡선과 범례·서식이 전송 대상입니다.

## 필요한 것

- Python 3.10~3.12 권장, Tkinter, `requirements.txt` (numpy, openpyxl, matplotlib, Pillow, Windows pywin32). Windows 자동 설치는 Python을 미리 설치해야 합니다. 로컬 그래프와 분석에는 Origin 또는 API 키가 없어도 됩니다.
- OriginPro 9.0: 선택적 연동 기능에만 필요. 라이선스 및 COM 등록은 사용자 환경에 따라 다릅니다.
- Gemini API 키: 선택적 AI 진단에만 필요. [Google AI Studio](https://aistudio.google.com/api-keys)에서 본인 키를 발급 → `4 분석` → `키 등록 / 변경`. 기본 모델 `gemini-3.1-flash-lite`, 모델 ID 변경 가능. 무료 등급과 한도는 [공식 요금표](https://ai.google.dev/gemini-api/docs/pricing)에서 확인. 앱은 자동 결제나 자동 유료 모델 전환을 하지 않습니다.
- v0.6과 동일한 Windows DPAPI 저장 위치를 사용하므로 같은 PC/계정의 기존 등록 키는 재사용됩니다. 키는 저장소에 포함되지 않습니다. AI 실행마다 전송할 수치 요약을 확인/승인합니다. 원본 파일/파일명은 보내지 않으며 무료 API 데이터는 제품 개선에 사용될 수 있으므로 미공개 데이터 전송 금지 또는 연구실 정책 준수. 키 없이 `진단용 요약 복사`로 기존 AI 웹 채팅에서 해석 가능.

## 시험해 보기

`examples/demo_cells.xlsx`는 `python demo_data.py`로 생성할 수 있는 합성 데이터입니다. 모두 5 cycles, 1,200 points/sheet, 시간 s, 전압 V, 전류 mA, Cycle 정수. 실제 셀 실험이 아닙니다.

| 입력 (`examples/`) | 기대 결과 |
|---|---|
| demo_cells.xlsx / Data_A_stable | 일정 ±45 mV, 5개 Cycle 기록, 기본 기준에서 Short 의심 미검출 |
| demo_cells.xlsx / Data_B_chatter | 5개 Cycle, Soft short 의심 C2 및 Hard short 의심 C4. 최초 Hard 이전 필터: C1~3, 720점. 최초 Soft 이전: C1, 240점 |
| demo_cells.xlsx / Data_C_CCD | 단계별 전류 변화 예제. CCD 유형, 면적 1 cm², 전류 mA 설정에서 CCD 후보 분석. 증가 단계와 종료 조건을 확인해야 하며 실제 CCD 측정 아님 |
| Data_A + Data_B 비교 | 전류 방향으로 분리 모드: 각 10개 곡선, 20개 곡선/2,400점. 범례 2개. 시료별 색상과 굵기 수정 가능 |

### 빠른 시작 예제

1. 앱 상단의 **예제 열기**: Data_B를 읽어 자동으로 Short 의심 마커가 표시됩니다.
2. `4 분석`에서 `최초 Hard short 의심 전 Cycle만` 선택: 720점 표시. 해제하면 1,200점으로 복귀.
3. `2 Figure`에서 Legend ON/OFF 확인. `현재 시료 이름 / 색상 / 선 굵기`로 범례를 수정합니다.
4. `Preview PNG 저장`으로 저장. AI 키가 없더라도 `진단용 요약 복사` 가능.
5. 비교 시연: Data_B를 `3 비교 → 현재 설정 추가`로 등록한 후 `1 데이터`의 시트를 Data_A로 변경, `3 비교`에서 새 이름으로 추가, `미리보기`. 각 시료의 전류 방향 분리 설정은 등록 전에 선택합니다.

## 수업 키워드

- **Dispersion:** Excel(시험기 데이터), Python(로컬 정량 분석), Origin(전문 그래프 편집), Gemini(선택적 클라우드 해석)의 분산된 기능을 연결합니다. 로컬 분석과 외부 AI 추론의 역할을 분리합니다.
- **Democratization:** X/Y 선택과 체크박스 기반 GUI로 코딩 없이 분석할 수 있으며, Origin이나 별도 API 키 없이도 예제로 핵심 기능을 체험할 수 있습니다.
- **Automation:** 시간 단위 변환, 사이클/전류 구간 분리, 복수 시료 Plot, 그룹·범례 생성 명령, 이상 신호 탐색, 분석 요약 생성을 자동화합니다. AI는 계산된 수치에 기반해 관찰/가설/검증을 짧게 제안합니다.

## 재현성 및 검증

`python test_bridge.py`, `python test_v04.py`, `python test_v06.py`, `python test_v07.py`를 순서대로 실행하면 모의 COM 및 분석 알고리즘 회귀 테스트를 수행할 수 있습니다. GUI는 Tk 디스플레이가 있는 환경에서 `python test_gui_v06.py`와 `python test_gui_v07.py`를 실행할 수 있습니다. 테스트에는 API 키나 Origin이 필요하지 않습니다. [검증 범위](docs/TEST_RESULTS.md) 참고.

### 한계

Short 탐지는 설정한 전압 하락/지속/노이즈 기준에 근거한 **의심 탐색**이며 실제 단락의 확정 또는 무단락 보증이 아닙니다. 정상적인 분극 변화·계면 접촉·장비 노이즈가 유사한 신호를 만들 수 있습니다. 실험 종류/측정 간격/전류 단위 및 완료 조건을 확인하세요. Preview 화면은 긴 곡선의 표시점을 경량화할 수 있지만 계산 및 Origin 전송에는 원본 측정점이 유지됩니다. 실제 Windows 설치/COM/DPAPI/라이브 Gemini API는 사용자 환경에서 확인해야 합니다.

## 구조

- `app.py`: Tkinter GUI / Plot orchestration
- `plot_core.py`, `time_units.py`, `preview_nav.py`: 읽기·분리·단위·미리보기
- `cell_analysis.py`, `metrics.py`: 로컬 정량 분석과 이상 탐지
- `origin_bridge.py`: Origin legacy COM 및 LabTalk 명령 생성
- `ai_diagnosis.py`: Gemini REST 연동, Windows DPAPI 키 관리
- `demo_data.py`, `examples/`, `test_*.py`: 재현용 합성 데이터와 테스트
- `docs/`: 상세 기준, 검증 범위, GitHub 업로드 안내

---

작성자: **[본인 학번 입력] [본인 이름 입력]**
