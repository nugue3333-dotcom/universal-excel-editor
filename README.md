# 만능 엑셀 편집기 (Universal Excel Editor)

Microsoft Office 버전과 무관하게(심지어 **Office가 설치되지 않은 Windows PC에서도**) `.xlsx`, `.xls`, `.xlsm`, `.csv` 파일을 열고 편집·저장할 수 있는 Windows 데스크탑 실행파일(`.exe`) 프로그램입니다.

## 주요 특징

### 1. 모든 오피스 버전 호환 (Office 미설치 PC 지원)
- **Excel 2007 ~ 2024 / Microsoft 365** (`.xlsx`)
- **Excel 97 ~ 2003 구버전** (`.xls`, BIFF8 OLE2)
- **매크로 사용 통합문서** (`.xlsm` — 기존 `.xlsm` 파일에 저장 시 내부 VBA 매크로 파트 보존)
- **CSV 파일** (`.csv` — UTF-8 BOM, UTF-8, 한국어 Windows CP949/EUC-KR 자동 감지 및 인코딩 선택 저장)
- **확장자 위장 파일 자동 판별**: 국내 ERP·쇼핑몰 등에서 `.xls` 확장자로 내려받지만 실제 내부가 `.xlsx`(ZIP)이거나 CP949 텍스트인 파일도 매직 바이트 분석으로 정상 열기
- **형식 변환 저장**: `.xls` ↔ `.xlsx` ↔ `.csv` 자유 변환
- **단일 실행파일 배포**: `.NET 8` 런타임이 내장된 단일 `.exe` 파일로 추가 설치 없이 바로 실행

### 2. 표준 스프레드시트 편집 + 서식 기능
- **다중 시트 관리**: 시트 추가, 이름 바꾸기, 복제, 삭제
- **수식 입력줄 (`fx`) 및 실시간 수식 재계산**: `=SUM()`, `=AVERAGE()`, `=IF()`, 시트 간 참조 등 수식 편집 및 결과 즉시 반영 (`F9` 재계산)
- **서식 편집 및 저장**: 글꼴, 글자 크기, 굵게(`Ctrl+B`), 기울임(`Ctrl+I`), 밑줄(`Ctrl+U`), 글자색, 셀 채우기 색, 좌/중/우 정렬, 줄바꿈, 테두리, 셀 병합/해제, 열 너비·행 높이 저장 및 자동 맞춤
- **앞자리 0 및 바코드 자동 보존**: `00123`, `01012345678`, `8801234567890` 같은 값이 숫자로 변환되어 앞자리 `0`이 사라지거나 지수(`8.80E+12`)로 깨지지 않도록 텍스트 서식(`@`)으로 자동 보호
- **데이터 작업**: 열 기준 오름차순/내림차순 정렬(머리글 유지 옵션), 찾기 및 바꾸기(`Ctrl+F`, `Ctrl+H`, 모든 시트 검색/대소문자/전체일치/수식검색), 셀 주소 이동(`Ctrl+G`)
- **행/열 편집 & 클립보드**: 행·열 삽입/삭제(병합 범위 자동 보정), 엑셀 호환 다중 셀 복사/잘라내기/붙여넣기(`Ctrl+C`/`X`/`V`), 실행 취소/다시 실행(`Ctrl+Z`/`Y`)
- **안전 저장**: 임시 파일에 먼저 기록한 뒤 원자적으로 교체하여 저장 중 원본 손상 방지, 드래그 앤 드롭 열기, 미저장 변경사항 경고
- **프린터 인쇄 및 미리보기 (`Ctrl+P` / `Ctrl+Shift+P`)**: Windows 연결 프린터 및 `Microsoft Print to PDF` 출력, 인쇄 미리보기, 페이지 설정(세로/가로 용지 방향, 용지·여백 설정, 모든 열 한 페이지 너비 맞춤, 매 페이지 1행 제목 반복 인쇄, 눈금선·행/열 머리글·페이지 번호 표시, 선택 영역만 인쇄)

## 실행 파일 위치

- Windows 64비트 단일 실행파일: `dist/win-x64/UniversalExcelEditor.exe`

## 개발 및 직접 빌드 방법

```powershell
# 테스트 실행
dotnet test tests/UniversalExcelEditor.Tests/UniversalExcelEditor.Tests.csproj

# Windows 64비트 단일 실행파일(.exe) 빌드
.\build-windows.ps1
```

## 프로젝트 구조

- `src/UniversalExcelEditor.Core`: 오피스 비의존 엑셀/CSV 파서·라이터, 수식 계산, 정렬, 찾기/바꾸기, Undo/Redo, 앞자리 0 보호 엔진 (`net8.0`)
- `src/UniversalExcelEditor.App`: Windows 네이티브 WinForms 데스크탑 UI (`net8.0-windows`)
- `tests/UniversalExcelEditor.Tests`: `.xlsx`/`.xls`/`.csv` 라운드트립 및 핵심 기능 자동 테스트 (`xUnit`)
