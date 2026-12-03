# 제조기업 생산실적 분석 및 업무 보고서 자동화

여러 Excel 생산실적 파일을 통합·검증하고, 대시보드와 Word/Excel 결과물을 생성하는 Python 3.13 프로젝트입니다. 생성형 AI, API 키, OCR, 외부 데이터베이스를 사용하지 않습니다.

## 프로젝트 구조

```text
manufacturing_ax/
├── app.py
├── report_engine.py
├── batch.py
├── requirements.txt
├── README.md
├── run_local.bat
├── run_batch.bat
├── input/                  # 일괄 처리할 원본 Excel
├── templates/
│   └── report_template.docx
├── output/                 # 자동 생성 보고서
└── examples/               # 실행 예제 및 샘플 데이터
```

## 입력 데이터 형식

현재 확인 가능한 샘플 통합문서(production_A/B/C.xlsx)의 첫 번째 시트는 다음 7개 열로 구성됩니다.

| 필수 열 | 내용 |
|---|---|
| 일자 | 생산 기준 일자 |
| 생산라인 | 생산라인 식별자 |
| 품목 | 생산 품목 또는 제품 |
| 계획수량 | 계획 생산 수량 |
| 생산수량 | 실제 생산 수량 |
| 불량수량 | 불량 수량 |
| 정지시간(분) | 설비 정지시간(분) |

`날짜`, `라인`, `제품`, `정지시간` 등 일부 흔한 열 이름도 자동으로 인식합니다. 첫 번째 시트를 읽습니다. `.xlsx`, `.xlsm`, `.xls`를 지원합니다.

**첨부 데이터 안내:** 이 프로젝트 작업 폴더에 사용자가 말한 별도 첨부 파일은 제공되지 않았습니다. 대신 주변 실습 폴더에서 동일한 열 구조의 `production_A.xlsx`, `production_B.xlsx`, `production_C.xlsx`를 확인해 샘플 데이터로 포함했습니다. 따라서 별도 첨부 데이터에 대한 분석 결과로 오인하면 안 됩니다.

## 데이터 검증 및 계산 기준

- 필수 열 누락, 비어 있는 필드, 날짜/숫자 형식 오류를 행 또는 파일 단위로 안내합니다.
- 완전히 동일한 중복 행은 한 번만 분석합니다.
- 음수 수량/정지시간과 불량수량이 생산수량보다 큰 행은 분석에서 제외하고 검증표에 기록합니다.
- 합계 달성률 = 생산수량 합계 ÷ 계획수량 합계 × 100
- 합계 불량률 = 불량수량 합계 ÷ 생산수량 합계 × 100
- 양품수량 = 생산수량 − 불량수량
- 분모가 0이면 예외를 발생시키지 않고 0%로 표시하며 보고서에 계산 불가 사유를 표시합니다.
- 생산라인/제품별 비율도 각 분류의 수량 합계로 계산하며 개별 비율의 단순 평균을 사용하지 않습니다.
- 필터는 날짜, 생산라인, 제품이며, 달성률 목표/불량률 허용 기준은 미달·초과 항목 추출에 사용합니다. 웹 대시보드와 생성 보고서는 동일한 필터·기준을 적용합니다.
- 관측할 수 없는 원인은 단정하지 않고, 설비 이력·검사 결과 등의 추가 확인 사항으로 안내합니다.

## Windows에서 가상환경 및 설치

1. [Python 3.13](https://www.python.org/downloads/)을 설치하고 설치 화면에서 **Add Python to PATH**를 선택합니다.
2. 프로젝트 폴더에서 PowerShell 또는 명령 프롬프트를 엽니다.
3. 아래 명령을 실행합니다.

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
```

PowerShell 실행 정책 때문에 활성화가 막히면 활성화 단계를 건너뛰고 `.venv\Scripts\python.exe -m pip install -r requirements.txt` 형식으로 실행해도 됩니다.

## 로컬 웹앱 실행

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py
```

또는 `run_local.bat`을 더블클릭합니다. 브라우저에서 열린 Streamlit 페이지에서:

1. 엑셀 파일을 여러 개 업로드하거나 `input` 폴더 자동 탐색을 선택합니다.
2. 필요하면 로컬 Windows의 다른 폴더 경로를 입력합니다.
3. 분석 기간, 생산라인, 제품, 달성률 목표, 불량률 허용 기준을 선택합니다.
4. 대시보드, 데이터 검증 결과, 자동 의견을 확인합니다.
5. **보고서 및 분석 Excel 생성**을 누르고 Word/Excel 파일을 다운로드합니다.

로컬 Windows에서 생성한 파일은 `output` 폴더에도 충돌하지 않는 시각 포함 파일명으로 자동 저장됩니다.

## 폴더 일괄 처리

처리할 Excel 파일을 `input` 폴더에 복사한 다음 실행합니다.

```powershell
.\.venv\Scripts\python.exe batch.py
```

또는 `run_batch.bat`을 더블클릭합니다. 결과는 `output` 폴더에 생성됩니다. 입력/출력 폴더를 바꾸려면 다음과 같이 실행할 수 있습니다.

```powershell
.\.venv\Scripts\python.exe batch.py --input-dir "D:\생산데이터" --output-dir "D:\분석결과"
```

## Streamlit Community Cloud 배포

Community Cloud 서버는 사용자 PC 파일시스템에 접근할 수 없도록 설계되어 있습니다. 따라서 클라우드에서는 파일 업로드와 브라우저 다운로드만 사용하고, 로컬 폴더 경로 입력 기능은 Windows 로컬 실행에서만 제공됩니다.

1. 프로젝트를 GitHub 저장소에 업로드합니다. `.venv`, `output` 결과, 비밀정보는 올리지 않습니다.
2. [Streamlit Community Cloud](https://share.streamlit.io/)에 로그인하고 **Create app**을 선택합니다.
3. 저장소, 브랜치, `app.py`를 지정해 배포합니다.
4. 앱에서 생산실적 Excel 파일을 업로드하고 결과를 다운로드합니다.

라이브러리 설치는 `requirements.txt`를 기준으로 수행됩니다. API 키나 Streamlit Secrets 설정은 필요하지 않습니다.

## GitHub에 업로드

```powershell
git init
git add .
git commit -m "Add manufacturing production analysis app"
git branch -M main
git remote add origin https://github.com/<계정>/<저장소>.git
git push -u origin main
```

`input` 폴더는 편의상 샘플 파일만 포함합니다. 실제 생산 자료가 공개 저장소에 올라가지 않도록 `.gitignore`와 GitHub 저장소 공개 범위를 확인하세요. 운영용 데이터는 저장소에 올리지 말고, 앱 업로드 또는 비공개 로컬 폴더를 이용하세요.

## 결과물

- Word: KPI, 라인/제품/일자 분석표, 6개 그래프, 검증 내역, 의견, 후속 조치
- Excel: `종합 요약`, `통합 생산실적`, `생산라인별 분석`, `제품별 분석`, `날짜별 분석`, `이상 항목 및 데이터 검증 결과` 시트
- 미달/초과 항목은 Excel에서 색상으로 구분됩니다.
- Word 기본 양식은 `templates/report_template.docx`입니다. 양식을 수정할 때 `{{CREATED_AT}}`, `{{PERIOD}}`, `{{REPORT_CONTENT}}` 자리표시자를 유지하세요.

## 예제 실행 결과

`examples/`에는 확인한 샘플 통합문서와 샘플 입력 구조를 둡니다. `input`에 예제 파일을 복사하고 `batch.py`를 실행하면 Word/Excel 예제가 `output`에 생성됩니다. `output`은 실행 결과로 채우며 원본 결과물을 덮어쓰지 않습니다.

## 알려진 제한 사항

- 현재 첨부된 별도 사용자 데이터는 작업 폴더에서 찾지 못해 제공된 샘플 3개로 검증합니다.
- 통합문서의 첫 번째 시트만 분석합니다.
- 파일 간 동일 레코드도 완전 동일한 7개 분석 필드 기준으로 중복 처리합니다.
- 정지시간은 입력값 그대로 합산하므로 각 행의 기록 단위/교대 기준이 일관적인지 확인해야 합니다.
- Word 차트는 matplotlib 시스템 글꼴에 따라 한글 글꼴 모양이 달라질 수 있습니다.
