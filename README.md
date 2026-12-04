<br>

<h1 align="center">📊 통계표 자동 매칭 시스템</h1>

<p align="center">
  지자체가 신청한 통계표를, 원자료 엑셀에서 맞는 표와 칸을 찾아 <b>자동으로 채워 주는</b> 데이터 구독 서비스
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.11-3776AB?logo=python&logoColor=white" />
  <img src="https://img.shields.io/badge/FastAPI-009688?logo=fastapi&logoColor=white" />
  <img src="https://img.shields.io/badge/openpyxl-217346?logo=microsoftexcel&logoColor=white" />
  <img src="https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white" />
  <img src="https://img.shields.io/badge/SQLite-003B57?logo=sqlite&logoColor=white" />
  <img src="https://img.shields.io/badge/Render-46E3B7?logo=render&logoColor=black" />
</p>

<br>

## 🌻 소개

담당자가 원자료 파일을 하나씩 열어 통계표 양식에 복사·붙여넣기 하던 작업을
**신청 → 승인 → 자동 생성 → 점검 → 다운로드** 흐름으로 바꿨습니다.

- 인턴 업무개선 프로젝트 (2026), 1인 개발 · 직접 발표
- 연결하지 못한 칸은 지어내지 않고 빈칸으로 두며, 이유를 `[확인 필요]`로 남깁니다

> 기관 원자료와 검증용 정답 파일은 공개할 수 없어 빼고, 공개 통계인 **KOSIS 자료(고용 4-1-x, 청년이동 3-3)** 만 넣었습니다.
> 그래서 시연 시 고용 패키지와 청년이동 표만 채워지고, 나머지 시트는 빈칸 + 이유로 표시됩니다.

## 📈 결과

| 항목 | 결과 |
| :-- | :-- |
| 담당자가 만든 통계표와 칸별 비교 | 58,628칸 중 **58,608칸 일치 (99.97%)** |
| 다른 20칸 | 모두 비공개 `*` 표기 차이 |
| 9월 신청분 작업 시간 | **793분 → 4분** |

## 📱 화면

| 구독 신청 | 신청 현황 조회 |
|:--:|:--:|
| <img src="docs/images/apply.png" width="400" /> | <img src="docs/images/status.png" width="400" /> |
| **담당자 승인 관리** | **승인 후 점검 화면** |
| <img src="docs/images/admin.png" width="400" /> | <img src="docs/images/check.png" width="400" /> |

## 🔑 주요 기능

### 📥 신청과 승인
- 기관명과 패키지(사업체 · 인구 · 청년 · 고용)를 골라 신청하면 추측할 수 없는 신청번호 발급
- 담당자가 승인해야만 통계표가 만들어지고 다운로드 가능

### 🧩 표·칸 자동 매칭
- 통계표 틀의 시트마다 맞는 원자료 표를 골라, 행 이름과 열 머리글로 칸을 연결
- KOSIS 원자료는 파일 이름이 아니라 메타정보의 통계표명으로 알아봄
- 기관명 자동 인식: `나주시`, `전라남도 나주시`, `광주 동구` 모두 인식, 시도만 적으면 그 범위 시군구 전부

### 🔍 점검 화면
- 채운 칸마다 원자료 파일을 다시 열어 대조
- 확인이 필요한 항목은 이유와 해결 방법(매핑표에 한 줄 추가)을 함께 표시
- 매핑표를 고친 뒤 **재생성**하면 빈칸이 채워지는지 바로 확인

### 🔒 보안
- 신청번호는 추측 불가(`secrets.token_hex`)
- 승인된 건만 다운로드
- 신청번호+이메일 본인 확인
- 파일은 웹에 공개되지 않는 폴더에서 서버가 확인 후 전달
- 모든 승인·다운로드 기록

## 🔄 시연 흐름

1. `/apply`에서 신청 → 신청번호 발급 (예: 기관명 `나주시`, 패키지 `고용`)
2. `/status`에서 조회 → "승인 대기" (이 상태에선 다운로드 불가)
3. `/admin`에서 승인 → 엑셀 자동 생성 → 점검 화면
4. `/status`에서 신청번호·이메일로 조회 → 다운로드 (신청자 파일에는 담당자 점검용 시트가 빠짐)
5. 매핑표에 한 줄 추가 → `/admin`에서 재생성 → 빈칸이 채워진 것 확인

## ⚙️ 동작 방식

| 파일 | 역할 |
| --- | --- |
| `report.py` | 패키지·기관별 통계표 생성의 중심. 틀 시트마다 맞는 원자료를 골라 채우고 점검 시트를 붙임 |
| `kosis.py` | KOSIS 원자료를 파일 이름이 아니라 메타정보의 통계표명으로 알아봄 |
| `sdc.py`, `sdc_fill.py` | SDC 자료를 읽어 틀 시트와 표를 매칭하고 칸 단위로 입력 |
| `sanggwon.py` | 시군구마다 이름이 다른 전통시장·상권 표 처리 |
| `mapping.py` | 담당자가 고치는 `매핑표.xlsx` (기관명 별칭, 행 이름, 구역, 합계 열) 읽기 |
| `main.py` | FastAPI 웹 (신청, 승인, 다운로드, 로그) |
| `verify_answers.py` | 담당자가 만든 통계표(정답 파일)와 칸별 비교 (정답 파일은 이 저장소에 없음) |
| `내부망용_만들기.py`, `통계표만들기.bat`, `사용법.txt` | 웹 없이 내부망 PC에서 같은 코드로 통계표를 만드는 버전 |

- 결과 엑셀의 점검 시트: `시연안내`(시트별 입력 칸 수와 확인 필요 사항), `매칭내역`(틀 항목명 ↔ 원자료 항목명), `자료출처`(칸마다 원자료 파일·시트·칸과 재대조 결과)

## 📁 자료 (data/)

- `통계표틀.xlsx`: 패키지·시트 양식. 목차의 'OO패키지'와 시트 번호로 패키지를 자동 인식
- `매핑표.xlsx`: 담당자가 직접 고치는 이름 보정표. 저장하면 다음 생성부터 반영
- `(고용4-1-x)…/`, `(청년3-3)청년이동/`: KOSIS 공개 통계 원자료
- SDC 자료(사업체·인구·청년 일부)는 비공개라 포함하지 않았습니다. `data/` 바로 아래에 두면 자동으로 읽습니다

## 🚀 실행

```bash
pip install -r requirements.txt
ADMIN_PASSWORD=원하는비번 uvicorn main:app --port 8000
```

- 서비스 안내 `/` · 구독 신청 `/apply` · 신청 현황 `/status` · 담당자(승인) `/admin`
- 담당자 화면은 `ADMIN_PASSWORD` 환경변수를 설정해야 열립니다 (아이디는 아무거나, 기본 비밀번호 없음)
- Render: 이 저장소를 Blueprint로 연결하면 `render.yaml`대로 실행 (환경변수 `ADMIN_PASSWORD` 입력)
