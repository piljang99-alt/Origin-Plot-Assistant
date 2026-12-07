# v0.7 검증 기록

개발 환경: Linux, Python, Tk 가상 디스플레이(Xvfb). 로컬 테스트는 네트워크/API 없이 실행. Windows 앱/OriginPro 설치 또는 실제 Gemini 호출은 검증하지 못함.

| 테스트 | 결과 |
|---|---|
| test_bridge.py | 통과: 모의 COM 2D 전송 / 1D fallback / 원본 끝점 / plot 개수 오류 검출 |
| test_v04.py | 통과: 분리 및 cycle 필터 / 안정 저전압 대조 / soft·hard 의심 탐색 |
| test_v06.py | 통과: 반복 급락·회복 / 동일 구간 soft→hard / CCD 및 용량·저항 지표 / 모의 Gemini REST |
| test_v07.py | 통과: 시료별 그룹 구간 1–3 / 4–5 / 중복 이름 독립 / 범례 대표 곡선 참조 / 폭 단위 / 옵션 / 예제 |
| test_gui_v06.py | 통과: short 마커 / 이전 cycle 필터 / 복귀 / cycle 선택 |
| test_gui_v07.py | 통과: 실제 GUI 예제 실행 / 2개 시료 20개 곡선 2400점 / 범례 이름·색·굵기 변경 / 범례 ON/OFF / Hard 이전 필터 1920점 |

실제 Origin의 Group, Legend, 색/굵기 동작은 모의 명령 검증만 수행. 실기에서 group increment가 남으면 Group 탭에서 None 설정. 실제 API 인증, Windows DPAPI 저장, 설치/EXE 제작 미검증. GUI 스크린샷은 합성 데이터의 실제 프로그램 실행 결과. 실제 단락 검증 데이터가 없으므로 정확도 성능 지표를 주장하지 않음.
