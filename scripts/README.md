# Cosmetics Industry Financial Data - Verification Scripts

## Overview
Excel 파일(`Cosmetics_Industry_Financial_Data.xlsx`)의 8개 화장품 기업 5개년 재무 데이터를 공식 소스로 교차검증하고 수정한 전체 스크립트.

## Files

| File | Scripts | Description |
|------|---------|-------------|
| `01_yfinance_comparison.py` | 12 | yfinance API로 Excel 데이터 초기 비교 (주가, 재무제표) |
| `02_sec_edgar_data.py` | 10 | SEC EDGAR XBRL API로 미국 기업(EL, COTY, ELF, IPAR, NUS) EPS/DPS/Shares 검증 |
| `03_fx_rates.py` | 5 | ECB 환율 검증 (frankfurter.dev API), EUR/JPY/KRW → USD |
| `05_excel_structure.py` | 5 | Excel 시트 구조 파악 (행 매핑, 셀 타입, 데이터소스 시트) |
| `06_shiseido_ifrs.py` | 2 | Shiseido JGAAP→IFRS 전환 데이터 비교 (EDINET 공식 자료) |
| `07_loreal_urd_verification.py` | 3 | L'Oreal URD(AMF 제출 서류) PDF 추출 후 BS 검증 |
| `08_amorepacific_verification.py` | 3 | Amorepacific DART/fnguide 교차검증, NI/EPS FY2021 수정 |
| `09_excel_apply_fixes.py` | 2 | Excel에 수정 사항 일괄 적용 (openpyxl) |
| `10_notion_upload.py` | 1 | 전체 8개 기업 검증 데이터 Notion 페이지 업로드 |
| `11_other.py` | 2 | 기타 (BS 정합성 검증, 최종 확인) |

## Data Sources Used
- **US Companies** (EL, COTY, ELF, IPAR, NUS): SEC EDGAR XBRL API
- **L'Oreal**: AMF Universal Registration Documents (URD PDF)
- **Shiseido**: EDINET Annual Securities Reports (IFRS)
- **Amorepacific**: DART 사업보고서 / fnguide
- **FX Rates**: ECB via frankfurter.dev API
- **Stock Prices**: yfinance (unadjusted close, FY-end date)

## Total Changes Applied
- Round 1: 16 fixes (stock prices, FX rates, shares, EPS, DPS)
- Round 2: 9 fixes (SEC EDGAR corrections)
- Round 3: 23 fixes (Shiseido IFRS, L'Oreal IntExp, LTD)
- Round 4: 2 fixes (Amorepacific NI/EPS FY2021)
- Round 5: 13 fixes (FX rates ECB 통일)
- **Total: 63 corrections**

## Requirements
```
pip install openpyxl yfinance requests
brew install poppler  # for pdftotext (URD PDF extraction)
```
