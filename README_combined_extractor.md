# SAP Financial Data Extractor

GUI 기반 재무데이터 추출 도구. **국내(DART)**, **미국(SEC EDGAR)** 기업의 재무제표(연간 · DART 한정 분기)를 IB 스타일 엑셀 파일로 저장합니다. SAP Presales용 분석 시트(SAP Value Proposition) 포함.

---

## 실행 방법

| 환경 | 실행 파일 |
|---|---|
| Mac | `run_mac.command` 더블클릭 |
| Windows | `run_windows.bat` 더블클릭 |

최초 실행 시 가상환경 생성 및 패키지 설치가 자동으로 진행됩니다 (1~2분 소요).  
이후 실행부터는 바로 앱이 열립니다.

> **Python 3.8 이상** 필요. [python.org](https://www.python.org/downloads/) 에서 설치 후 "Add Python to PATH" 체크.

---

## 입력 항목

| 항목 | 설명 |
|---|---|
| 기업 구분 | 국내 (DART) / 미국 (SEC EDGAR) |
| DART API 키 | 국내 기업 선택 시 필요. [DART OpenAPI](https://opendart.fss.or.kr) 에서 발급 |
| 기업명 또는 티커 | 국내: 한글 회사명, 미국: 주식 티커 (예: `AAPL`, `SAP`, `MSFT`) |
| 분석 기간 | 시작 연도 / 종료 연도 (예: 2020 ~ 2025) |
| 조회 방식 | `annual` / `quarterly` — 분기 조회는 DART 전용 (아래 [분기 조회](#분기-조회) 참고) |
| 저장 경로 | 기본값: 스크립트 폴더 내 `Financial_Output/` |
| SAP Value Proposition | 체크 시 SAP 솔루션 분석 시트를 함께 생성 (연간 조회 전용) |

---

## 출력 파일

`<저장경로>/<기업명>_<시작연도>_<종료연도>_<추출일시>.xlsx`

### 시트 구성

| 시트 | 내용 |
|---|---|
| **Cover** | 기업명, 원본 통화, 환율, 분석 기간, 데이터 출처 요약 |
| **Income Statement** | 손익계산서 전체 계정 |
| **Balance Sheet** | 재무상태표 전체 계정 |
| **Cash Flow** | 현금흐름표 전체 계정 |
| **Financial Metrics** | 재무지표 (계산이 끝난 숫자 값으로 기록 — Excel 수식이 아님) |
| **SAP Value Proposition** | SAP 솔루션 매핑·로드맵 시트 (선택 항목) |

### 표시 단위

- 금액: **백만원 (KRW Millions)** — 원본 통화 → KRW 환율 자동 변환
- EPS: 원본 통화 주당 (KRW 변환 미적용)

---

## 분기 조회

**조회 방식** 드롭다운에서 `annual` / `quarterly` 를 선택합니다.

- **DART 전용** — SEC EDGAR는 연간 조회만 지원하며, 이 드롭다운이 비활성화됩니다
- 연도 범위와 함께 시작·종료 분기(1~4)를 지정하면 컬럼 헤더가
  `FY2024` 대신 `FY2024Q1`, `FY2024Q2` … 형식으로 표기됩니다
- 출력 파일명: `<기업명>_FY2024Q1_FY2025Q2_<추출일시>.xlsx`
- SAP Value Proposition 시트는 연간 데이터 기준이므로 분기 조회 모드에서는
  체크박스가 비활성화됩니다

---

## 데이터 소스별 특이사항

### 국내 (DART)
- DART OpenAPI의 연결재무제표(CFS) 우선, 없으면 별도재무제표(OFS) 사용
- EDGAR와 동일한 표준 계정 레이아웃(canonical line-item layout)으로 출력됩니다 (ADR 0026).
  원본 XBRL 계정을 그대로 나열하던 방식은 더 이상 사용하지 않으므로,
  표준 레이아웃에 매핑되지 않는 비표준 공시 항목은 표시되지 않습니다 —
  두 소스의 시트 구조를 통일하기 위해 감수한 트레이드오프입니다.
- 연도별 귀속 손익 불일치 발생 시 로그에 ⚠ 경고 표시

### 미국 (SEC EDGAR)
- SEC EDGAR XBRL 데이터 사용
- US GAAP 기준

---

## Financial Metrics — 계산 지표 목록

| 지표 | 정의 |
|---|---|
| 매출 성장률 (YoY) | (당기 매출 − 전기 매출) / 전기 매출 |
| 매출총이익률 | 매출총이익 / 매출 |
| 영업이익률 | 영업이익 / 매출 |
| 순이익률 | 당기순이익 / 매출 |
| EBITDA Margin | EBITDA / 매출 |
| ROE | 당기순이익 / 자본총계 |
| ROA | 당기순이익 / 자산총계 |
| 부채비율 | 부채총계 / 자본총계 |
| 유동비율 | 유동자산 / 유동부채 |
| DIO (재고회전일수) | 재고자산 / 매출원가 × 365 |
| DSO (매출채권회전일수) | 매출채권 / 매출 × 365 |
| DPO (매입채무회전일수) | 매입채무 / 매출원가 × 365 |
| CCC (현금전환주기) | DIO + DSO − DPO |
| FCF | 영업활동현금흐름 − \|CapEx\| |
| FCF 전환율 | FCF / 매출 |
| CapEx / 매출 | 자본지출 / 매출 |
| R&D / 매출 | 연구개발비 / 매출 |
| 이자보상배율 | 영업이익 / 이자비용 |
| 순부채 | 총차입금 − 현금 |
| EV / EBITDA | (시가총액 + 순부채) / EBITDA |

---

## SAP Value Proposition 시트

`sap_kb.yaml` 파일에 정의된 SAP 솔루션 매핑을 기반으로 자동 생성됩니다.

| 항목 | 내용 |
|---|---|
| 재무 현황 요약 | 핵심 Pain Point 자동 진단 (수익성·유동성·운전자본 등) |
| Governing Message | Pain Point별 SAP 접근법 (제품명·솔루션 포함) |
| 주요 개선과제 | Phase별 솔루션 매핑 (즉시 실행 / 단기 / 중기) |
| 구현 로드맵 | Phase 1~3 액션 플랜 및 KPI 목표 |

### SAP KB 업데이트 방법

제품명 변경·신제품 출시 시 **코드 수정 없이** `modules/sap_kb.yaml` 만 편집:

```yaml
meta:
  version: "2026-Q2"
  last_updated: "2026-05-12"

pain_solutions:
  profitability:
    primary: "SAP S/4HANA Finance"
    secondary: "SAP Analytics Cloud (FP&A)"
    approach_text: >
      SAP S/4HANA Finance와 SAP Analytics Cloud로 ...
```

앱 재시작 시 자동 반영됩니다.

---

## 폴더 구조

```
Combined/
├── main.py                         # GUI 진입점
├── run_mac.command                 # Mac 실행 런처
├── run_windows.bat                 # Windows 실행 런처
├── requirements.txt                # Python 패키지 목록
├── modules/
│   ├── dart_client.py              # DART OpenAPI 추출
│   ├── edgar_client.py             # SEC EDGAR XBRL 추출
│   ├── excel_builder.py            # Excel 빌더 (IB 스타일)
│   ├── financial_metrics.py        # 지표 계산 로직
│   ├── comparable_analysis.py      # 비교 분석
│   └── sap_kb.yaml                 # SAP 솔루션 지식베이스 (분기 업데이트)
└── Financial_Output/               # 출력 파일 저장 위치 (자동 생성)
```

---

## 알려진 한계

| 항목 | 내용 |
|---|---|
| DART 비상장사 | DART에 공시 의무가 없는 비상장 소규모 법인은 조회 불가 |
| EPS (해외) | 원본 통화 주당 기준 표시. KRW 환산값은 별도 계산 필요 |
