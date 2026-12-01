# neovue-bu-tools

NEOVUE BU 설비 데이터 정리·분석 도구 모음. NEOVUE 표시는 창 제목·exe 이름에만 (결과 엑셀에는 넣지 않음). 세 툴 모두 같은 화면 디자인(머리글 · 카드 · 파란 실행 버튼)과 `(made by Kwakwonyong)` 표시.

## 포함 도구

### OneClick (`OneClick/`) — Tool A v1.7.6 (`NEOVUE_OneClick_정리`)
BU 설비 광학 데이터(CA410, LMK6)를 양식 Excel에 자동 정리하는 Tkinter GUI 도구.
v1.5부터 BU/WU 공정능력(Cp/Cpk) 시트, LD 모델 자동 체크, 누적 DB 적재를 지원.
v1.5.1부터 누적 DB 기본 위치가 `문서\BU_Tools\BU_History_DB.xlsx` (트렌드 리포트와 같은 파일).
v1.5.2부터 화면 디자인을 Tool B·트렌드 리포트와 통일.

v1.7.0: 다른 날짜를 고르면 짝 파일·저장 폴더가 따라감 · 여러 날짜 연속 정리 · EEPROM Hex 글자 서식 · 양식 경로 고정.
v1.7.1: 모델별 EEPROM 번지표 · 10진수 → Hex 변환 · 결과 파일의 모델 코드를 LotID 기준으로.
v1.7.2: EEPROM 번지표를 툴 안에서 편집.
v1.7.3: BU Image도 함께 정리 (한 번 실행으로 Daily data와 BU_Image 엑셀).
v1.7.4: 함께 만든 BU_Image 엑셀도 가운데 정렬 (Tool B v0.9.2와 같은 서식).
v1.7.5: BU_Image 엑셀의 LotID 열 너비 자동.
v1.7.6: 양식과 다른 모델이 있으면 경고하고 누적 DB에서 제외할지 물어봄.

- `One_click_정리.py` - 화면
- `oneclick_process.py` - 데이터 처리 · `oneclick_images.py` - BU Image 함께 정리 (Tool B 로직 사용)
- `oneclick_inputs.py` - 짝 파일 찾기 · EEPROM Hex · 날짜 폴더 찾기 · 연속 정리 (화면 없음)
- `oneclick_models.py` - 다른 모델 찾기 · DB에서 제외
- `eeprom_dialog.py` - EEPROM 번지표 편집 창 · `oneclick_help.py` - 사용법 내용
- `NEOVUE_OneClick_정리_v1.7.6.spec` - PyInstaller spec (이전 버전 spec은 git 기록에)
- `양식_Daily data_BU설비_광학데이터_날짜.xlsx` - 기본 양식 파일

### BU_LotID (`BU_LotID/`) — Tool B v0.9.3 (`NEOVUE_BU_DATA_정리`)
BU/WU 이미지 파일을 LotID 단위로 묶어 Excel로 정리하는 Tkinter GUI 도구.
v0.6부터 결과 엑셀에 공정능력 시트 추가 (판정 = 그 실행에서 고른 측정 CSV 전체, 이미지 정리본 LotID는 참고로 표시).
설정 화면에서 끌 수 있음. 결과 시트는 v0.5와 같음.
v0.8: 다시 실행하면 바뀐 이미지만 복사·자르기(결과 폴더의 `.crop_cache.json`에 기록) — 결과 폴더·엑셀은 처음부터 만든 것과 같음.
v0.8.1: 복사 폴더(`_LotID_latest_v1`)를 만들지 않고 원본에서 바로 자름 (원본은 읽기만 함).
v0.9.0: OneClick과 같은 화면·로그 · 결과 엑셀 `BU_Image 정리_날짜_시간.xlsx`(날짜 폴더에 저장) · 날짜 따라가기 · 여러 날짜 연속 정리.
v0.9.1: NG 시트(규격 미달만 이미지와 함께, 맨 앞) · 누락 시트 · 잘린 이미지 폴더 `BU_Image 정리_이미지`.
v0.9.2: 결과 · NG · 누락 시트의 글자와 이미지를 가운데 정렬 · 가운데 맞춤.
v0.9.3: 첫 열 너비를 LotID 길이에 맞춤.

- `bu_sheet_style.py` - 가운데 정렬 · LotID 열 너비
- `bu_extra_sheets.py` - NG · 누락 시트
- `bu_image_inputs.py` - 이미지·측정 데이터 짝 찾기 · 날짜 폴더 찾기 (화면 없음)
- `BU_organize_gui_v05.py`, `BU_organize_one_click_v05.py` - 소스 (파일 이름은 v0.5 그대로)
- `NEOVUE_BU_DATA_정리_v0.9.3.spec` - PyInstaller spec
- `neovue_bu_data.ico` - 세 툴 공용 아이콘 (exe·창 아이콘)

### Trend (`Trend/`) — BU 트렌드 리포트 v0.8.2 (`NEOVUE_BU_TREND_리포트`)
측정일·이벤트 한 표, 통합정리 파일 끌어다 놓기/선택 → 이벤트만 입력, 이벤트별 트렌드 리포트(거시·미시).
v0.3: 리포트 '엑셀 열기'·'폴더 열기' 버튼, '변화 감지' 시트(읽는 법·경고 기준·의미/확인할 것).
v0.4: 이벤트 요약 핵심 그림(한눈 보드 · Cpk+NG율) · 결론 메모 칸, 미시 시트 이벤트별 접기.
v0.5: WU -100(측정 이상값) 제외·알람, 색좌표 확대 그림, 측정일별 색좌표 이동, 변화 감지 '내용' 열.
v0.6: 측정일을 끌어서 이벤트로 옮기기 · 되돌리기(Ctrl+Z) · 수정 즉시 반영(저장은 뒤에서) · 리포트 진행률 버튼 · 휘도/CR 박스플롯.
v0.7: 리포트 자동 저장(문서\BU_Tools\리포트) · 지표 선택 기억 · DB 표시 정리.
v0.8: 리포트 가독성 — 이벤트 요약을 노트북 한 화면 폭에, 거시 그래프를 주제별 구역(바로가기)으로, 이벤트 색을 모든 그래프·표에서 같게, 미시는 측정일별 표 먼저.
v0.8.1: Tool A가 넣은 행을 되돌리기·저장이 덮어쓰지 않음 · Tool A 적재분 자동 표시.

- `BU_trend_report.py` - GUI
- `trend_report.py` - 통합정리 파일 읽기·리포트 생성 로직
- `NEOVUE_BU_TREND_리포트_v0.8.2.spec` - PyInstaller spec

### 공용 모듈 (`common/`)
`capability.py`(계산) · `capability_sheet.py`(공정능력 시트) · `charts.py`(그림) · `history_db.py`(누적 DB) · `eeprom.py`(모델별 EEPROM 번지표 · Hex) · `batch.py`(여러 날짜 연속 정리) · `ui_style.py`(공용 화면 스타일 · 아이콘 · 파일 열기)

### 시험 (`tests/`)
- `make_test_datalogs.py` - 실측 Daily data로 시험용 CA410/LMK6 DataLog 생성(재측정 중복·LD 모델 포함)
- `make_fake_daily.py` - 실측 파일이 없을 때 같은 형식의 가상 Daily data 생성 (`make_test_datalogs.py` 입력용).
  가상 데이터로는 `test_common.py` 앞쪽의 실측 값 비교 4건(Cp/Cpk 기대값·NG 수·비정규 경고)만 맞지 않고 나머지는 모두 확인 가능
- `test_common.py` - 공정능력 값(양식 19행 수식 포함)·LD 감지·누적 DB(중복 방지·날짜 묶기·공용 위치) 검증
- `test_oneclick_v17.py`, `test_eeprom_model.py`, `test_eeprom_dialog.py`, `test_bu_image_v090.py`, `test_ideas.py`, `test_center.py`, `test_other_model.py`, `test_trend_sync.py` - Tool A · Tool B · 트렌드 동기화 시험 (인자 없이 실행)
- `run_tool_a.py`, `run_tool_b.py`, `run_tool_c.py` - 화면 없이 Tool A·Tool B·트렌드 리포트를 끝까지 실행

## 빌드

처음 한 번 패키지 설치 (v1.5부터 matplotlib, 트렌드 v0.2부터 tkinterdnd2):

```powershell
python -m pip install pandas openpyxl numpy pillow matplotlib tkinterdnd2 pyinstaller
```

각 도구 폴더에서 실행 (공용 모듈은 spec이 `../common`에서 함께 묶음).
`python -m PyInstaller`로 실행하면 패키지를 설치한 그 파이썬으로 빌드됩니다.

```powershell
cd OneClick;  python -m PyInstaller --noconfirm NEOVUE_OneClick_정리_v1.7.6.spec
cd ..\Trend;  python -m PyInstaller --noconfirm NEOVUE_BU_TREND_리포트_v0.8.2.spec
cd ..\BU_LotID; python -m PyInstaller --noconfirm NEOVUE_BU_DATA_정리_v0.9.3.spec
```

- 성공하면 마지막 줄에 `Build complete! The results are available in: <경로>`가 나오고, exe는 그 경로(명령을 실행한 폴더의 `dist`)에 생깁니다.
- `build`·`dist`가 비어 있으면 빌드가 중간에 멈춘 것입니다. 창에 나온 `[빌드 중단]` 또는 `ERROR`/`Traceback` 줄이 원인입니다.
- spec은 빌드 전에 공용 모듈(`common/`)과 필요한 패키지를 점검하고, 빠진 것이 있으면 설치 명령과 함께 멈춥니다.
- `Build complete!`까지 나왔는데 `dist`가 비어 있으면 백신(V3 등)이 exe를 검역한 경우입니다.
- exe는 파일 하나(onefile)로 유지. 실행마다 묶인 파일을 임시 폴더에 풀기 때문에, spec에서 이 툴이 쓰지 않는 큰 패키지(pyarrow 등)를 빼고 UPX 압축을 끔 (2026-11-27)
- 그래프 글꼴 목록은 `%LOCALAPPDATA%\BU_Tools\matplotlib`에 한 번 만들어 두고 다시 씀 (이전에는 exe 실행마다 새로 만듦)

## Tool A 입력 파일 (호기별)

| 호기 | 색좌표 칸 | BU/WU 칸 | 차이 |
|---|---|---|---|
| 3호기 | `LVDataLog.csv` | `LMK6DataLog.csv` | Panel_ID에 '-' 구분 (정리 시 '-' 제거) |
| 4호기 | `CA410DataLog.csv` | `LMK6DataLog.csv` | 앞쪽에 WPC_* 열 추가 (사용 안 함), 일부 값 앞 공백 |

두 호기 모두 Daily data 양식에 같은 열로 들어감. EEPROM 값은 16진수 글자로 유지('06'이 6이 되지 않음).

## EEPROM 번지표 (Tool A v1.7.1)

exe 옆 `EEPROM_번지표.json` (없으면 처음 실행할 때 만듦, 화면의 'EEPROM 번지' → '설정'에서 편집)

```json
{"models": {"VMA129BLAC01": {"address": 59, "format": "auto"}}}
```

- LotID의 모델 코드로 번지를 찾음. 번지표에 없는 모델은 실행 전에 입력할지 물어보고, 입력하지 않으면 추측하지 않고 비워 둠
- format: `auto`(A~F가 있으면 Hex, 100~255가 있으면 10진수 → Hex 변환, 판단할 수 없으면 값을 바꾸지 않고 알림) · `hex` · `dec`
- 누적 DB에는 `EEPROM_값`·`EEPROM_번지`로 저장 (예전 `EEPROM_59` 열은 읽을 때 자동 전환)

## 버전 규칙

세 자리(`X.Y.Z`)로 올리고, 새로 만드는 도구는 `0.0.1`부터 시작.

## 세 툴 공통 화면 (2026-11-24, Tool A v1.6 · Tool B v0.7 · 트렌드 v0.7)

- 노트북(1366×768, 125% 배율) 화면에 맞춰 열리고, 넘치면 스크롤
- 오류는 '무엇이 문제고 어떻게 하면 되는지'로 안내 (파일이 엑셀에서 열려 있음 → 닫고 다시 실행 등), 원문은 마지막 줄에
- 머리글 '? 사용법' — 순서·칸 설명·자주 나는 문제. exe 옆에 이름에 'Manual'이 들어간 파일을 두면 거기서 바로 열림
- 실행 버튼이 진행률로 채워지고 끝나면 초록 '완료' (완료 팝업 없음)

## 배포 zip

`python scripts/make_release_zip.py <출력.zip>` — 한글 파일 이름(spec·양식·체크리스트)이 Windows에서 깨지지 않게 묶음

## WU -100 (측정 이상값)

LMK6가 측정에 실패하면 WU에 -100을 남깁니다. 세 툴 모두 이 행을 Cp/Cpk·그림 계산에서 빼고 알림을 표시합니다.
(Tool A·B 공정능력 시트 4행, 트렌드 리포트 이벤트 요약·변화 감지 시트, 트렌드 Raw 시트 '분석 제외' 열)

## 누적 DB

- 위치: `문서\BU_Tools\BU_History_DB.xlsx` — Tool A와 트렌드 리포트가 exe 위치와 상관없이 같은 파일을 씀
- 이전 버전처럼 exe 옆에 DB가 있으면 처음 실행 때 공용 DB로 합침 (원본 파일은 그대로 둠). 다른 위치를 쓰려면 각 툴의 'DB 변경'
- 같은 측정(LotID+측정 시각, 또는 LotID+WU+BU 값)은 다시 넣지 않음 → Tool A 결과 파일을 트렌드에 다시 넣어도 중복 없음
- 데이터 삭제 전에는 DB 옆에 `BU_History_DB.backup.xlsx` 복사본을 남김

## 요구사항

- Python 3.11+
- pandas, openpyxl, numpy, Pillow, matplotlib (v1.5부터), tkinterdnd2 (트렌드 v0.2부터)
- PyInstaller (빌드 시)
