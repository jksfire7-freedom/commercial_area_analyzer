[README.md](https://github.com/user-attachments/files/36354598/README.md)
# Commercial Area Analyzer (상권 입지 분석 · 보고서 자동 생성기)

<img src="commercial_area_analyzer.png" width="96" align="right" alt="program icon">

공공데이터(소상공인 상가정보 · 행정안전부 인허가 · 서울시 상권분석서비스 · 통계청 SGIS · 한국부동산원 R-ONE ·
국토교통부 실거래가 · OpenStreetMap)와 현장 입력값을 결합해 상권 입지를
**유동인구 · 매출 및 소비 · 점포 및 경쟁 · 배후지 특성 · 입지 및 비용** 5개 영역(각 20점, 100점 만점)으로 평가하고,
지표마다 출처·품질을 따져 **데이터 신뢰도**를 함께 산출한 뒤, 지도·차트·분석 방법이 포함된
**PowerPoint / PDF 보고서**를 자동으로 만드는 Windows 데스크톱 프로그램입니다.

- 버전: **4.0.0**
- 게시자: **K.S Ju** (문의: jksfire@naver.com)
- 대상 환경: Windows 10/11 64-bit
- 빌드 환경: 프로젝트 전용 **Python 3.15.3** 가상환경 (PC에 설치된 다른 Python 버전과 독립)

> **사용권 안내** — 이 프로그램의 사용 시 개발자의 정식 사용 허락이 필요합니다.
> 프로그램 실행 시 표시되는 사용권 동의 창에서 **[동의]** 를 눌러야 실행되며,
> [동의하지 않음]을 누르거나 창을 닫으면 실행이 차단됩니다. 자세한 내용은 `LICENSE.txt` 참고.

---

## 목차

1. [주요 기능](#1-주요-기능)
2. [폴더 구성](#2-폴더-구성)
3. [빌드 방법](#3-빌드-방법)
4. [사용 방법](#4-사용-방법)
5. [분석 방법 요약](#5-분석-방법-요약)
6. [데이터 저장 위치](#6-데이터-저장-위치)
7. [버전 업데이트 절차 (개발자용)](#7-버전-업데이트-절차-개발자용)
8. [문제 해결](#8-문제-해결)
9. [보안 설계](#9-보안-설계)
10. [라이선스와 출처](#10-라이선스와-출처)
11. [변경 이력](#11-변경-이력)

---

## 1. 주요 기능

| 영역 | 내용 |
|---|---|
| 사용권 동의 | 실행할 때마다 동의 창 표시, [동의] 외(동의하지 않음·닫기·Esc)는 실행 차단 |
| 분석 정보 | 분석자·의뢰인 성명, 분석 일시(자동 표시 + 달력·시각 목록으로 수정) |
| 지도 | 2D 일반 / 위성 지도 (네이버 API 키 사용 시 네이버, 없으면 OpenStreetMap·Esri), 정적 확대·광역 지도 |
| 필수 데이터 입력 | `analyzer_data` 5개 영역 입력란(25항목) — **[공공데이터로 자동 채우기]** 로 서울 상권·SGIS·R-ONE·OSM 값 입력, 항목별 출처 기록 (자동=초록, 사용자=파랑) |
| 상권 분석 (v4) | 5개 영역 × 20점: 유동 규모·동선·피크 적합도 / 손익분기 대비 매출·증감 추세 / 시장 포화도·폐업률·영업 지속성·프랜차이즈 / 주거·직장·소득·집객시설 / 임대료 부담·안전여유·공실률·교통·주차 |
| 손익분기점 | 환산임대료(보증금×12%/12+월세)+관리비+인건비+기타+권리금·시설 상각(60개월) → BEP 매출, 보수·기준·낙관 시나리오 |
| 데이터 신뢰도 | 지표별 품질(실측 1.0 · 통계 0.8 · 참고 0.7 · 입력 0.6 · 모델 0.4 · 기본값 0.25 · 미확보 0) 가중 평균, 영역별 신뢰도·미확보 지표 표시 |
| 분석 지원 DB 업데이트 | 상단 청록색 **[분석 지원 DB 업데이트]** — 버전(기준시점) 비교 → 없으면 수정일시 비교 → 판단 불가 시 다시 받기 |
| 분석 방법 | **[분석 방법]** 탭: 왼쪽 주제 목차 9개 + 오른쪽 본문(수직 스크롤). 필수 데이터 체계·데이터 제공 기관·절차·영역별 계산식·등급·신뢰도·DB 현황·유의사항. **DB 업데이트 시 기준시점·연동 상태 자동 반영** |
| 보고서 | PPTX 약 22장 / PDF 약 9~10쪽 — 표지·핵심 지표·지도·영역별 분석·BEP·필수 데이터 확보 현황·사용 DB·**주제별 분석 방법·근거·계산식** |
| 분석 이력 | DB 자동 기록, 검색, 상세 보기, 입력값 불러오기, CSV 내보내기(5개 영역 점수·신뢰도 포함), **인쇄·인쇄 미리보기**, 행 단위 무결성 서명 |
| 작업 완료 보고 | 모든 작업이 끝나면 실행 단계·결과 요약 창 → **[확인]** 시 진행률 0% 로 초기화, 단계 표시 비움 |
| 백업·복원 | 분석 이력과 API 키를 **양자 내성 암호(ML-KEM-768 + AES-256-GCM)** 로 백업, 복원 시 4중 정합성 검사 |
| API 키 보호 | 지도 키 + 공공데이터 키 5종을 Windows DPAPI 결속 저장, 실행 중 메모리 암호화(CryptProtectMemory), 로그·오류 메시지 자동 마스킹 |
| 진행률 | 우측 하단 **작업 진행률** 표시부 — 단계 설명·백분율·경과 시간, CSV 적재는 **[작업 취소]** 가능(전체 되돌림) |
| 프로그램 업데이트 | 상단 우측 주황색 **[프로그램 업데이트]** 버튼 — 새 버전이 있으면 다운로드, 없으면 "업데이트 된 버전이 존재하지 않습니다!" |
| 화면 분리 | 모든 화면 배치를 Qt Designer `.ui` 파일(`ui\`)로 분리 — 코드 수정 없이 화면 편집 가능 |
| 자가 진단 | `--selftest` : UI 파일·암호 모듈·DB·보고서 생성을 점검 (빌드 직후 EXE 에 자동 실행) |

---

## 2. 폴더 구성

### 2.1 저장소(Git)에 포함되는 파일

```
commercial_area_analyzer\
├─ commercial_area_analyzer.py      프로그램 소스 (동작 로직, APP_VERSION)
├─ ui\                              화면 정의 (Qt Designer .ui, 실행 시 로드)
│   ├─ main_window.ui               메인 창: 헤더(업데이트 버튼) · 입력 패널 · 탭 · 작업 진행률
│   ├─ license_dialog.ui            사용권 동의 창
│   ├─ update_dialog.ui             프로그램 업데이트 다운로드 창
│   ├─ password_dialog.ui           백업/복원 비밀번호 창
│   ├─ history_detail_dialog.ui     분석 이력 상세 창 (인쇄 버튼)
│   ├─ data_keys_dialog.ui          공공데이터 API 키 설정 창
│   ├─ db_update_dialog.ui          분석 지원 DB 업데이트 선택 창
│   └─ job_summary_dialog.ui        작업 완료 보고 창
├─ commercial_area_analyzer.ico     프로그램 아이콘 (투명 배경, 16~256px)
├─ commercial_area_analyzer.png     아이콘 PNG (README·설치 폴더용)
├─ tools\make_icon.py               아이콘 생성기 (python tools\make_icon.py)
├─ version_info.txt                 EXE 파일 속성 (빌드 시 APP_VERSION 과 자동 동기화)
├─ LICENSE.txt                      사용권 안내 (설치 화면 동의 페이지에도 사용)
├─ build_exe.bat / .ps1             프로그램 빌드 (Python 3.15.3 격리 가상환경 → EXE)
├─ build_installer.bat / .ps1       설치 파일 빌드 (Inno Setup → Setup.exe)
├─ commercial_area_analyzer.iss     Inno Setup 설치 스크립트 (UTF-8 BOM)
├─ requirements_caa.lock.txt        패키지 버전 고정 목록 (첫 빌드 성공 후 생성)
├─ README.md                        이 문서
└─ .gitignore
```

### 2.2 빌드하면 생기는 항목 (저장소 제외, `.gitignore` 대상)

| 폴더/파일 | 내용 |
|---|---|
| `.venv_caa\` | 프로젝트 전용 가상환경 (Python 3.15.3) |
| `.python_runtime\` | 프로젝트 전용 Python 3.15.3 (공식 NuGet 패키지, 시스템 미설치) |
| `dist\CommercialAreaAnalyzer\` | 빌드 결과 (폴더째 배포) |
| `installer\` | 설치 파일 `CommercialAreaAnalyzer_Setup_<버전>.exe` + `.sha256` |
| `redist\` | VC++ 런타임 (설치 파일 동봉용) |
| `build_exe.log`, `build_installer.log` | 빌드 로그 |

---

## 3. 빌드 방법

### 3.1 프로그램 빌드 (`build_exe.bat`)

1. 프로젝트 폴더에서 **`build_exe.bat`** 를 더블클릭합니다. (관리자 권한 불필요)
2. 처음 실행하면 공식 Python 3.15.3 (NuGet 포터블 패키지)을 `.python_runtime\` 에 받아 가상환경 `.venv_caa\` 를 만듭니다.
   PC에 다른 버전의 Python 이 있어도 **사용하거나 수정하지 않습니다.**
   - 기준 Python 버전을 바꾸면(예: 3.12.7 → 3.15.3) 이전 버전으로 만든 `.venv_caa\` 는 자동으로 다시 만들고,
     다른 버전용 `requirements_caa.lock.txt` 는 무시한 뒤 새 버전 기준으로 다시 작성합니다.
     사용하지 않는 이전 런타임 폴더(`.python_runtime\3.12.7-amd64\`)는 직접 지워도 됩니다.
3. 진행 단계 (`build_exe.log` 에 전체 기록)

| 단계 | 내용 |
|---|---|
| 1/9 | Python 3.15.3 확보 (포터블 → 설치된 3.15.3 → 다운로드 순, PSF 디지털 서명 검증) |
| 2/9 | 이 빌드 창의 환경 변수만 격리 (PATH·PYTHONHOME·PIP_* 정리) |
| 3/9 | 가상환경 준비 (버전·기준 Python 이 다르면 자동 재생성) |
| 4/9 | 패키지 설치 (`requirements_caa.lock.txt` 가 있으면 같은 버전으로 고정 설치) |
| 5/9 | 소스 자가 진단 (`--selftest`) |
| 6/9 | PyInstaller 빌드 — `ui\` 폴더·아이콘·`version_info.txt` 반영 |
| 7/9 | 빌드된 EXE 자가 진단 (`--selftest`, 실패 시 빌드 중단) |
| 8/9 | 패키지 버전 고정 목록 저장 |
| 9/9 | 중간 파일 정리 (`build\`, `.cache\` 등) |

4. 결과: `dist\CommercialAreaAnalyzer\CommercialAreaAnalyzer.exe`

#### 파일 속성 (`version_info.txt`)

EXE 의 **속성 → 자세히** 탭과 설치 파일(Setup.exe) 속성에 아래 값이 그대로 적용됩니다.

| 속성 | 값 |
|---|---|
| CompanyName | K.S Ju |
| FileDescription | Commercial Area Analyzer |
| FileVersion | 4.0.0.0 (APP_VERSION 자동 반영) |
| InternalName | CommercialAreaAnalyzer |
| LegalCopyright | K.S Ju |
| OriginalFilename | CommercialAreaAnalyzer |
| ProductName | Commercial-Area-Analyzer |
| ProductVersion | 4.0.0.0 (APP_VERSION 자동 반영) |

- `FileVersion` / `ProductVersion` 은 빌드할 때마다 소스의 `APP_VERSION` 과 비교해 다르면 `version_info.txt` 를 **새로 작성**합니다.
- 나머지 값은 파일에 적힌 값을 유지하므로, 바꾸려면 `version_info.txt` 를 직접 수정하세요.
- `build_installer.bat` 은 같은 값을 Inno Setup 설치 파일 속성(VersionInfo*)에도 적용합니다.

### 3.2 `build_exe.bat` 실행 옵션

옵션은 여러 개를 함께 쓸 수 있습니다. 예) `build_exe.bat clean onefile`

#### 빌드 형태·검증

| 옵션 | 동작 |
|---|---|
| (없음) | 폴더 빌드 (`dist\CommercialAreaAnalyzer\`) — **권장**, 시작이 빠르고 설치 파일 제작에 필요 |
| `onefile` | 단일 EXE (`dist\CommercialAreaAnalyzer.exe`) — 배포는 간편하나 실행할 때마다 압축을 풀어 시작이 느림, 설치 파일 제작 불가 |
| `notest` | 빌드된 EXE 자가 진단 생략 (권장하지 않음) |

#### 패키지 버전

| 옵션 | 동작 |
|---|---|
| (없음) | `requirements_caa.lock.txt` 가 있으면 그 버전으로 설치 (재현 가능한 빌드) |
| `update` | 고정 목록을 무시하고 최신 호환 버전 설치 → 성공하면 목록 갱신 |
| `nolock` | 고정 목록을 쓰지도 남기지도 않음 |
| `keeplock` | (호환용, 기본 동작과 같음) |

#### 가상환경·Python

| 옵션 | 동작 |
|---|---|
| `clean` | 가상환경 `.venv_caa\` 재생성 (패키지 꼬임 해결) |
| `cleanall` | 프로젝트 전용 Python 도 다시 받아 처음부터 빌드 |
| `portable` | 프로젝트 전용 포터블 Python 3.15.3 만 사용 |
| `system` | PC에 설치된 Python 3.15.3 만 사용 (없으면 중단) |
| `installer` | python.org 공식 설치 프로그램으로 `.python_runtime\` 에 사용자 단위 설치 (PATH·연결 변경 없음) |

#### 정리

| 옵션 | 동작 |
|---|---|
| (없음) | 성공 시 `build\`, `.cache\`, 다운로드 파일 삭제 (가상환경·dist·로그·고정 목록·기준 Python 유지) |
| `nocleanup` | 중간 파일 모두 유지 (빌드 문제 분석용) |
| `purgeruntime` | 기준 Python(`.python_runtime\`)까지 삭제 — 다음 빌드 때 가상환경을 자동 재생성 |

#### PowerShell 직접 실행 (고급 옵션)

```powershell
# 사내 프록시를 거쳐 다운로드
powershell -ExecutionPolicy Bypass -File build_exe.ps1 -Proxy http://proxy.local:8080
# 오프라인: 미리 받아 둔 Python 패키지 사용 (.nupkg 또는 python-3.15.3-amd64.exe)
powershell -ExecutionPolicy Bypass -File build_exe.ps1 -PythonPackage D:\offline\python.3.15.3.nupkg
# 특정 python.exe 지정 (정확히 3.15.3 64-bit 여야 함)
powershell -ExecutionPolicy Bypass -File build_exe.ps1 -PythonExe "C:\Python315\python.exe"
# 다른 Python 버전으로 빌드
powershell -ExecutionPolicy Bypass -File build_exe.ps1 -PythonVersion 3.14.11 -Clean
# 다운로드 파일 SHA-256 검증
powershell -ExecutionPolicy Bypass -File build_exe.ps1 -ExpectedSha256 <64자리 해시>
```

| 매개변수 | 설명 |
|---|---|
| `-PythonVersion` | 사용할 정확한 Python 버전 (기본 3.15.3) |
| `-PythonSource` | `Auto`(기본) / `Portable` / `System` / `Installer` |
| `-PythonExe` | 사용할 python.exe 절대 경로 |
| `-PythonPackage` | 오프라인 설치용 로컬 패키지 경로 |
| `-ExpectedSha256` | 다운로드 패키지가 일치해야 할 SHA-256 |
| `-Proxy` | 다운로드·pip 프록시 (이 빌드 창에만 적용) |
| `-OneFile` `-Clean` `-CleanAll` `-UpdatePackages` `-SkipSelfTest` `-NoCleanup` `-PurgeRuntime` `-NoLock` | 위 배치 옵션과 같음 |
| `-SkipSignatureCheck` | PSF 서명 검증 생략 (권장하지 않음) |

#### PyInstaller 에 전달되는 주요 옵션 (`build_exe.ps1` 6단계)

| 옵션 | 이유 |
|---|---|
| `--onedir` / `--onefile` | 빌드 형태 |
| `--windowed` | 콘솔 창 없이 GUI 만 표시 |
| `--noupx` | 실행 파일 압축 안 함 (백신 오탐·DLL 손상 방지) |
| `--add-data ui;ui` + `--hidden-import PySide6.QtUiTools` | `.ui` 화면 파일을 함께 넣고 실행 시 로드 |
| `--hidden-import PySide6.QtPrintSupport` | 분석 이력 인쇄·인쇄 미리보기 (v4.0) |
| `--icon commercial_area_analyzer.ico` + `--add-data ...ico;.` | EXE 아이콘 + 창·작업 표시줄 아이콘 |
| `--version-file version_info.txt` | 파일 속성(자세히 탭) |
| `--add-data fonts;fonts` | `fonts\*.ttf` 가 있을 때만 (예: NanumGothic, OFL). 맑은 고딕은 라이선스상 포함하지 않음 |
| `--hidden-import kyber_py.ml_kem` | 양자 내성 암호 모듈 |
| `--collect-submodules Cryptodome.Cipher` `--collect-binaries Cryptodome` | AES-GCM 네이티브 모듈 |
| `--exclude-module cryptography` | v3.0 에서 `DLL load failed while importing _rust` 오류를 일으킨 패키지 제외 |
| `--exclude-module tkinter PyQt5 PyQt6 IPython notebook pytest` | 불필요한 모듈 제외 (용량·충돌 방지) |

### 3.3 배포 (설치 파일 없이)

`dist\CommercialAreaAnalyzer\` **폴더 전체**를 압축해 전달합니다. (`_internal\` 폴더가 함께 있어야 실행됩니다.)

### 3.4 설치 파일 만들기 (Inno Setup)

#### 준비

1. Inno Setup **6.3 이상** 설치: `winget install JRSoftware.InnoSetup` 또는 https://jrsoftware.org/isdl.php
2. `build_exe.bat` 으로 **폴더 빌드**(기본)를 먼저 완료

#### 실행

```
build_installer.bat              VC++ 런타임 동봉 (대상 PC에 없을 때만 설치)
build_installer.bat novcredist   VC++ 런타임 미동봉
```

결과: `installer\CommercialAreaAnalyzer_Setup_4.0.0.exe` (+ `.sha256`)

PowerShell 고급 옵션:

```powershell
# ISCC.exe 위치 직접 지정
powershell -ExecutionPolicy Bypass -File build_installer.ps1 -IsccPath "D:\Inno Setup 6\ISCC.exe"
# 프록시를 거쳐 VC++ 런타임 다운로드
powershell -ExecutionPolicy Bypass -File build_installer.ps1 -Proxy http://proxy.local:8080
# 코드 서명 (인증서가 있는 경우). $f = 서명할 파일, 작은따옴표로 감싸기
powershell -ExecutionPolicy Bypass -File build_installer.ps1 -SignToolCmd 'signtool.exe sign /a /fd sha256 /tr http://timestamp.digicert.com /td sha256 $f'
```

#### 설치 파일 동작

- 설치 화면에 **사용권 동의 페이지**(LICENSE.txt) 표시
- 기본은 현재 사용자 설치(관리자 권한 불필요), 설치 화면에서 모든 사용자 설치 선택 가능
- 설치 파일 속성(자세히 탭)은 `version_info.txt` 와 같은 값
- 업그레이드 시 실행 중인 프로그램을 자동으로 닫고, 이전 버전 라이브러리(`_internal`)를 정리
- 제거 시 프로그램 데이터(분석 이력 DB·API 키·로그) 삭제 여부를 묻고 **기본값은 [아니요]**

#### 무인(자동) 설치 · 제거

```
CommercialAreaAnalyzer_Setup_4.0.0.exe /VERYSILENT /SUPPRESSMSGBOXES /NORESTART
CommercialAreaAnalyzer_Setup_4.0.0.exe /VERYSILENT /ALLUSERS        (관리자 권한 필요)
"%LOCALAPPDATA%\Programs\Commercial Area Analyzer\unins000.exe" /VERYSILENT
```

#### `.iss` 파일 수정 안내

- 파일 인코딩은 **UTF-8 (BOM)** 을 유지하세요 (한글 메시지).
- `AppId` 는 업그레이드·제거 식별값이므로 **절대 변경하지 마세요.**

### 3.5 소스로 직접 실행 (개발용)

```
.venv_caa\Scripts\python.exe commercial_area_analyzer.py
.venv_caa\Scripts\python.exe commercial_area_analyzer.py --selftest
```

---

## 4. 사용 방법

### 4.1 화면 구성

| 위치 | 내용 |
|---|---|
| 상단 헤더 | 프로그램 이름·버전, 청록색 **[분석 지원 DB 업데이트]**, 주황색 **[프로그램 업데이트]** |
| 좌측 ① 분석 정보 | 분석자 성명, 의뢰인 성명, 분석 일시 (달력 · 10분 단위 시각 목록 · [지금]) |
| 좌측 ② API 키 | 네이버 Maps Key ID / Secret, 저장·삭제·PQ 백업·복원, **[공공데이터 API 키 설정…]** |
| 좌측 ③ 공공데이터 | 상가정보 CSV, 인허가 CSV 수동 적재 (여러 파일, 교체/추가) |
| 좌측 ④ 분석 대상 | 주소, 업종, 반경, 현장 사진(최대 6장) |
| 좌측 ⑤ 필수 데이터 | 5개 영역 접이식 입력(아래 표) + **[공공데이터로 자동 채우기]** |
| 좌측 하단 | [지도 보기], [분석 실행 및 보고서 생성] (Ctrl+R) |
| 우측 탭 | 2D 지도 · 위성 지도 · 분석 결과 · **분석 방법(주제 목차)** · 분석 이력 · 작업 로그 |
| 우측 하단 | **작업 진행률** — 현재 단계, 백분율, 경과/소요 시간, [작업 취소] |

⑤ 상권 분석 필수 데이터 (`analyzer_data.xlsx` 의 5개 영역)

| 영역 | 입력 항목 | 자동 채움 출처 |
|---|---|---|
| ① 유동인구 | 일 유동인구, 주중 비중, 피크 시간대, 주 고객 연령, 주 이동 동선 | 서울시 길단위인구(시간대·요일·성·연령) |
| ② 매출 및 소비 | 평균 객단가, 참고 월 매출, 변동비율(원가율) | 서울시 추정매출(매출÷결제건수) |
| ③ 점포 및 경쟁 | 현장 확인 동종 점포 수 (0 = 자동) | 상가정보·인허가·서울 점포 (분석 시 자동 산출) |
| ④ 배후지 특성 | 주거인구, 세대수, 직장인구, 월평균 소득 | 서울시 상주·직장인구·소득 / SGIS 읍면동 통계 |
| ⑤ 입지 및 비용 | 월 임대료, 보증금, 권리금, 시설 투자, 관리비, 인건비, 기타 고정비, 전용면적, 층, 공실률, 역 거리, 주차 | R-ONE 공실률·㎡당 임대료(×면적), OSM 역·주차장 |

입력란 배경: **초록** = 공공데이터 자동 채움(마우스를 올리면 출처 표시), **파랑** = 사용자 입력, 흰색 = 기본값.
자동 채우기는 사용자가 직접 입력한 값을 덮어쓰지 않으며, 보고서의 '필수 데이터 확보 현황'에 항목별 출처·품질로 기록됩니다.

창은 화면 크기에 맞춰 열리고, 컨트롤이 잘리지 않는 한도까지 자유롭게 줄이거나 늘릴 수 있습니다.
좌측 입력 영역은 세로 스크롤됩니다.

### 4.2 기본 흐름

1. 실행 → 사용권 동의 창에서 **[동의]**
2. (최초 1회) **[공공데이터 API 키 설정…]** 에서 키 등록 → **[분석 지원 DB 업데이트]**
3. 분석자·의뢰인 성명 입력, 분석 일시 확인
4. 주소·업종·반경 입력 → **[지도 보기]** 로 위치 확인
5. **[공공데이터로 자동 채우기]** → 나머지(임대 조건·비용·동선·층 등)는 현장 확인 후 직접 입력
6. **[분석 실행 및 보고서 생성]** → 저장 폴더 선택 → PPTX/PDF 생성, 이력 자동 저장
7. 작업 완료 보고 창에서 결과 확인 → [확인] (진행률 0% 초기화)

키가 하나도 없어도 동작합니다. 이때 확보하지 못한 지표는 기본값·모델 추정으로 계산되고 **데이터 신뢰도가 낮게** 표시됩니다
(신뢰도 50% 미만이면 등급 옆에 '신뢰도 낮음(참고용)' 이 붙습니다).

### 4.3 작업 진행률 · 작업 완료 보고

| 작업 | 진행률 표시 |
|---|---|
| 분석 지원 DB 업데이트 | DB 별 버전 확인 → 다운로드 페이지·건수 기준 %, **[작업 취소]** 가능(받은 DB 는 유지) |
| 자동 채우기 | 좌표 → 서울 상권 → SGIS → R-ONE → OSM |
| 분석·보고서 생성 | 좌표 → 지도 로딩·캡처 → 정적 지도 → [근거 수집] 점포·인허가·서울·SGIS·R-ONE·실거래가·OSM → 5개 영역 계산 → 분석 방법 구성 → 차트 → PPTX → PDF → 이력 저장 |
| CSV 적재 | 파일 크기로 행 수를 추정해 실제 처리 행 기준 %, **[작업 취소]** 시 적재 전체 되돌림 |
| 암호화 백업·복원 | 키 유도(scrypt) → ML-KEM → 암호화/복호화 → 검증 단계별 표시 |
| CSV 내보내기 · 업데이트 확인 · 지도 보기 | 단계별 표시 |

작업이 끝나면(성공·실패·취소 모두) **작업 완료 보고** 창이 열립니다.
제목(✔ 완료 / ℹ 알림 / ✖ 실패·중단), 결과 요약, 시작·종료 시각과 소요 시간, 작업 결과 표, 시각별 **실행 단계 기록**을 보여 주며
작업에 따라 [폴더 열기] [PDF 열기] [분석 방법 보기] 버튼이 함께 표시됩니다.
**[확인]** 을 누르면 작업 진행률이 **0%** 로 돌아가고 옆의 단계 문구·경과 시간 표시가 지워집니다.

### 4.4 분석 이력 · 인쇄 · 백업

- 분석할 때마다 분석 일시·분석자·의뢰인·주소·입력값(출처 포함)·결과·보고서 경로가 DB에 기록됩니다.
- **검색**: 분석자, 의뢰인, 주소 키워드, 기간(체크 후 날짜 지정)
- **🖨 인쇄 미리보기 / 🖨 인쇄** (A4 가로, `Ctrl+P` = 미리보기)
  - 아무 행도 선택하지 않으면: 현재 검색 결과 목록(화면 정렬 순서) 인쇄
  - 행을 선택하면: 선택 목록 + 건별 상세(종합 점수·신뢰도·영역별 점수·BEP·사용 DB·미확보 지표 등)를 한 장씩 인쇄
  - 미리보기 창에서 확대·페이지 설정·인쇄가 가능하며, 프린터로 *Microsoft Print to PDF* 를 고르면 PDF 로 저장됩니다.
  - [상세 보기] 창의 **[🖨 인쇄…]** 로 한 건만 인쇄할 수도 있습니다.
- **PQ 암호화 백업** (`*.capqh`): 선택한 이력 또는 전체 → 비밀번호(10자 이상) 지정
- **복원**: 병합(중복 제외) 또는 교체(복원 전 현재 이력 스냅샷 자동 보관)
- 무결성 열이 **⚠ 변조 의심** 이면 DB 가 프로그램 밖에서 수정된 것입니다.
- v3 이하에서 만든 이력도 그대로 검색·상세 보기·인쇄됩니다(신뢰도 열은 `v3` 로 표시).

### 4.5 API 키

| 키 | 발급처 | 쓰이는 곳 |
|---|---|---|
| 네이버 클라우드 Maps Client ID/Secret | https://console.ncloud.com | 지도·지오코딩·정적 지도 (없으면 OSM·Esri) |
| 공공데이터포털 일반 인증키 (Decoding) | https://www.data.go.kr | 상가(상권)정보 반경 조회, 지방행정 인허가(일반·휴게음식점·제과점), 상업업무용 실거래가 — 포털에서 각 API **활용신청** 필요 |
| 서울 열린데이터광장 인증키 | https://data.seoul.go.kr | 서울시 상권분석서비스 (상권 영역·추정매출·점포·길단위인구·상주/직장인구·집객시설·소득소비·상권변화지표) |
| SGIS 서비스 ID / 보안 Key | https://sgis.mods.go.kr/developer | 읍면동 인구·가구·사업체 통계, 좌표 → 행정동 |
| 한국부동산원 R-ONE 인증키 | https://www.reb.or.kr/r-one | 상업용부동산 임대동향조사 (공실률·㎡당 임대료) |

- 키 없이도 OpenStreetMap 지도·지오코딩으로 동작합니다. 키가 없는 DB 는 건너뛰고 분석합니다.
- 네이버 지도를 쓰려면 NCP 콘솔 → Maps 애플리케이션의 **Web 서비스 URL** 에 `http://localhost` 를 등록하세요.
- 공공데이터 키 5종은 **[공공데이터 API 키 설정…]** 창에서 입력 → [🔒 암호화 저장]. 빈 칸은 기존 키 유지, 저장된 키는 마스킹(앞 4자)만 표시됩니다.
- [PQ 암호화 백업] / [백업 복원] (`*.capqk`) : 지도 키와 공공데이터 키를 **모두** 백업·복원 (v3 백업 파일도 복원 가능)

### 4.6 분석 지원 DB 업데이트 (청록색 버튼)

분석에 쓰는 공공데이터 DB 를 표로 보여 주고, 체크한 DB 를 다시 받습니다.

| DB | 제공 기관 | 방식 · 갱신 | 버전 판단 |
|---|---|---|---|
| 상가(상권)정보 전국 파일 | 소상공인시장진흥공단 | 파일 · 분기 | 공공데이터포털 목록 정보의 기준일(`_YYYYMMDD`) → 없으면 수정일 |
| 상가(상권)정보 반경 조회 API | 소상공인시장진흥공단 | API · 분기 | 분석한 지점만 다시 조회 |
| 지방행정 인허가 (일반·휴게음식점·제과점) | 행정안전부 | API · 일간 | 분석한 시군구·업종만 다시 조회 |
| 지방행정 인허가 CSV | 행정안전부 | 수동 적재 | [인허가 CSV 적재] 로 갱신 |
| 서울시 상권분석서비스 | 서울시·서울신용보증재단 | API · 분기 | 최신 기준 분기(STDR_YYQU_CD) 비교 |
| SGIS 총조사 주요지표 | 국가데이터처(통계청) | API · 연간 | 기준 연도 |
| 상업용부동산 임대동향조사 | 한국부동산원 R-ONE | API · 분기 | 최신 기준시점(WRTTIME) 비교 |
| 상업업무용 부동산 매매 실거래가 | 국토교통부 | API · 월간 | 최근 3개월 다시 조회 |
| OpenStreetMap 시설 정보 | OSM 기여자 | API · 수시 | 판단 불가 → 다시 받음 |

1. **버전 정보가 있으면** 로컬 버전과 비교해 다를 때만 다운로드
2. **버전이 없으면** 원격 수정일시와 마지막으로 받은 일시를 비교
3. **둘 다 판단할 수 없으면** 판단 없이 다시 받음

- 지점별 조회형 DB(반경 조회·인허가·SGIS·실거래가·OSM)는 지금까지 분석에 사용한 지점·지역만 다시 받습니다. 처음 분석하는 지점은 분석할 때 자동으로 받습니다.
- 상가정보 전국 파일은 공공데이터포털이 자동 다운로드 주소를 제공하지 않으면 '실패 — 수동 적재 안내'로 표시됩니다.
  이때는 표에서 행을 선택하고 **[선택 DB 포털 열기]** → 파일을 받아 **[상가정보 CSV 적재]** 하세요 (반경 조회 API 키가 있으면 파일 없이도 분석 가능).
- 업데이트가 끝나면 **[분석 방법] 탭의 'DB 현황'·데이터 기준시점** 과 이후 생성하는 보고서의 분석 방법·사용 DB 페이지에 자동 반영됩니다.

### 4.7 프로그램 업데이트 (주황색 버튼)

1. **[프로그램 업데이트]** 를 누르면 배포된 최신 버전을 확인합니다.
2. 현재보다 높은 버전이 없으면 **"업데이트 된 버전이 존재하지 않습니다!"** 를 표시합니다.
3. 새 버전이 있으면 다운로드 창이 열립니다 (배포 위치 정보는 표시하지 않음).
   - 설치 파일(Setup.exe) 우선 표시, SHA-256 값이 제공되면 무결성 검증
   - [설치 실행] 시 디지털 서명 확인 후 설치 프로그램을 실행하고 이 프로그램은 종료

### 4.8 화면(.ui) 편집

`ui\*.ui` 파일을 **Qt Designer** (`.venv_caa\Scripts\pyside6-designer.exe`)로 열어 배치·문구·크기를 바꿀 수 있습니다.
코드는 `objectName` 으로 컨트롤을 찾으므로 **objectName 은 바꾸지 마세요.**
바꾼 뒤 `build_exe.bat` 으로 다시 빌드하면 반영됩니다. (빌드된 폴더의 `_internal\ui\` 를 직접 바꿔도 다음 실행부터 반영)

### 4.9 단축키 · 명령줄 옵션

| 입력 | 동작 |
|---|---|
| `Ctrl+R` | 분석 실행 및 보고서 생성 |
| `Ctrl+P` (분석 이력 탭) | 분석 이력 인쇄 미리보기 |
| 주소 입력란에서 `Enter` | 지도 보기 |
| `CommercialAreaAnalyzer.exe --selftest` | 자가 진단 → `%LOCALAPPDATA%\CommercialAreaAnalyzer\selftest.log` |
| `CommercialAreaAnalyzer.exe --version` | 버전 출력 |

---

## 5. 분석 방법 요약

프로그램의 **[분석 방법]** 탭과 보고서의 '상세 분석 방법·분석 근거·계산 방법' 장에 주제별로 같은 내용이 들어 있습니다
(9개 주제: 필수 데이터 체계 · 분석 근거(데이터 제공 기관) · 분석 절차 · 계산 방법 ①②③ · 종합 평가·등급·신뢰도 · 분석 지원 DB 현황 · 유의사항).
이 내용은 `build_methodology()` 가 **현재 DB 상태와 분석 결과로 매번 새로 구성**하므로 DB 를 업데이트하면 기준시점이 자동으로 바뀝니다.

| 영역 (20점) | 세부 배점 | 주요 계산 |
|---|---|---|
| ① 유동인구 | 규모 12 · 동선 5 · 업종 피크 적합도 3 | 규모 = 로그 척도(500명→0, 50,000명→12) / 피크 적합도 = 업종 피크 시간대 유동 비중 ÷ 균등 분포 비중 |
| ② 매출 및 소비 | 손익분기 대비 매출 16 · 매출 증감 4 | 서울: 분기 추정매출 ÷ 3 ÷ 유사업종 점포 수 / 그 외: (유동×0.018×동선·층 계수 + 직장×0.040 + 주거×0.025) ÷ (동종+1) × 객단가 × 30일 |
| ③ 점포 및 경쟁 | 시장 포화도 8 · 폐업률 6 · 영업 지속성 4 · 프랜차이즈 2 | 점포당 배후수요 = (유동×0.3×동선계수 + 주거 + 직장) ÷ (동종+1) / 개·폐업률 = 최근 1년 개업(폐업) ÷ (현재 영업 + 최근 1년 폐업) × 100 / 평균 영업 기간·1·3년 생존율 |
| ④ 배후지 특성 | 주거 6 · 직장 6 · 소득 4 · 집객시설 4 | 주거·직장 = 로그 척도 / 소득 200만→1점, 400만→4점 / 집객시설 = 역×2 + 마트·백화점×1 + 학교·관공서×0.5 + 병원×0.3 + 정류장×0.2 |
| ⑤ 입지 및 비용 | 임대료 부담 8 · 안전여유 6 · 공실률 2 · 교통 3 · 주차 1 | 환산임대료 = 보증금×12%/12 + 월세 / 월 고정비 = 환산임대료 + 관리비 + 인건비 + 기타 + (권리금+시설투자)÷60 / **BEP 매출 = 월 고정비 ÷ (1 − 변동비율)** / 안전여유 = (추정 매출 − BEP) ÷ 추정 매출 |

| 항목 | 기준 |
|---|---|
| 등급 | A 80↑ · B 65~79 · C 50~64 · D 50 미만 (신뢰도 50% 미만이면 '신뢰도 낮음(참고용)' 병기) |
| 데이터 신뢰도 | Σ(지표 가중치 × 품질 계수) ÷ Σ 지표 가중치 × 100 → 높음 75%↑ · 보통 50~74% · 낮음 50% 미만 |
| 품질 계수 | 공공 실측·추정 1.0 · 공공 통계(지역 단위) 0.8 · 공개 참고 0.7 · 사용자 입력 0.6 · 모델 추정 0.4 · 기본값 0.25 · 미확보 0 |
| 매출 시나리오 | 보수 / 기준 / 낙관 = 기준 매출 × (1 ∓ 불확실성), 불확실성 = 실측 15% · 사용자 25% · 모델 35% |

전환율·계수·배점 기준값은 프로그램 상단 상수(`CAPTURE_RATE_*`, `FLOW_FACTOR`, `FLOOR_FACTOR`, `DEPOSIT_RATE`, `AMORTIZE_MONTHS`, `QUALITY` 등)에 모여 있으며,
계산식을 바꾸면 `build_methodology()` 의 설명도 함께 수정해야 화면·보고서 설명이 일치합니다.

> 서울시 추정매출은 카드 결제 기반 **분기 합계**이므로 월 매출은 ÷3, 점포당 매출은 유사업종 점포 수로 나눈 값입니다.
> 길단위인구의 일 평균 환산(분기 값 ÷ 3)은 서울시 산출 기준 변경에 따라 달라질 수 있어 '참고용'으로 표시합니다.

---

## 6. 데이터 저장 위치

`%LOCALAPPDATA%\CommercialAreaAnalyzer\`

| 파일 | 내용 |
|---|---|
| `commercial_cache.db` | 상가정보·인허가·지오코딩 캐시·**분석 지원 DB(서울 상권·R-ONE·SGIS·실거래가·OSM 캐시, 버전 정보)**·분석 이력 (SQLite, WAL) |
| `downloads\` | 분석 지원 DB 업데이트 중 받은 원본 파일 (상가정보 전국 파일 등) |
| `apikeys.bin` | 지도·공공데이터 API 키 (DPAPI 암호화) |
| `history_integrity.key` | 이력 무결성 서명 키 (DPAPI 암호화) |
| `logs\app.log` | 실행 로그 (1MB × 5개 순환, 비밀값 마스킹) |
| `selftest.log` | 자가 진단 결과 |
| `history_before_restore_*.db` | 이력 '교체' 복원 전 자동 스냅샷 |

창 위치·마지막 입력값은 레지스트리 `HKCU\Software\CommercialAreaAnalyzer` 에 저장됩니다 (API 키는 저장하지 않음).

---

## 7. 버전 업데이트 절차 (개발자용)

1. `commercial_area_analyzer.py` 의 `APP_VERSION = "x.y.z"` 수정
2. `build_exe.bat` 실행 → `version_info.txt` 의 FileVersion/ProductVersion 이 `x.y.z.0` 으로 **자동 재작성**, EXE 속성 반영
3. `build_installer.bat` 실행 → `installer\CommercialAreaAnalyzer_Setup_x.y.z.exe` (설치 파일 속성도 동일)
4. 이 README 의 버전 표기와 **변경 이력** 갱신
5. GitHub 저장소에 **Release** 게시 → 사용자 프로그램의 [프로그램 업데이트] 버튼이 인식
   - Tag: `vx.y.z` (예: `v4.1.0`, `CommercialAreaAnalyzer-v4.1.0` 도 인식)
   - 첨부 파일: `CommercialAreaAnalyzer_Setup_x.y.z.exe` (설치 파일 이름에 `Setup` 포함 권장)
   - 초안(Draft)·사전 배포(Pre-release)는 업데이트 대상에서 제외
   - Release 없이 Tag 만 올린 경우에는 해당 Tag 의 **소스 코드 zip** 을 내려받도록 안내

```
git tag v4.1.0
git push origin v4.1.0
# GitHub 웹 → Releases → Draft a new release → Tag v4.1.0 → Setup.exe 첨부 → Publish
```

---

## 8. 문제 해결

### 실행

| 증상 | 조치 |
|---|---|
| `DLL load failed while importing _rust` | v3.0 의 `cryptography` 패키지 문제 → v3.0.1 부터 `pycryptodomex` 로 교체. `build_exe.bat clean` 으로 다시 빌드 |
| "UI 파일을 찾을 수 없습니다" | 배포 시 `_internal\ui\` 가 빠짐 → `dist\CommercialAreaAnalyzer\` 폴더 전체를 복사 |
| 지도 탭이 비어 있음 | 인터넷 연결 확인, 사내망이면 지도 서버(OSM/Esri/네이버) 차단 여부 확인 |
| 네이버 지도가 인증 오류 | NCP 콘솔 Web 서비스 URL 에 `http://localhost` 등록, Maps 서비스 신청 확인 |
| "프로그램이 이미 실행 중입니다" | 작업 표시줄의 기존 창 사용 (비정상 종료 후에는 다음 실행 때 자동 해제) |
| DB 업데이트에서 '인증키 필요' | [공공데이터 API 키 설정…] 에서 해당 키 등록 (공공데이터포털은 API 별 **활용신청 승인** 필요) |
| DB 업데이트 '실패 — SERVICE_KEY…/INFO-100' | 키 오타 또는 승인 대기. 공공데이터포털은 **Decoding 키** 입력 |
| 서울 지표가 반영되지 않음 | 분석 지점이 서울시 상권 영역에서 1km 이상 떨어져 있거나 서울 상권 DB 미수신 → [분석 지원 DB 업데이트] |
| 인쇄 미리보기가 비어 있음 | 설치된 프린터가 없으면 Windows 설정 → 프린터에서 *Microsoft Print to PDF* 활성화 |
| 오류 원인 확인 | `%LOCALAPPDATA%\CommercialAreaAnalyzer\logs\app.log`, `CommercialAreaAnalyzer.exe --selftest` |

### 빌드

| 증상 | 조치 |
|---|---|
| Python 다운로드 실패 | 프록시: `-Proxy`, 오프라인: `-PythonPackage` 사용 |
| 패키지 설치 실패 | `build_exe.bat update` (최신 호환 버전), 그래도 실패하면 `build_exe.bat clean update` |
| EXE 자가 진단 실패 | `build_exe.log` 의 `FAIL` 줄 확인 → 대부분 패키지 문제이므로 `build_exe.bat clean` |
| QtWebEngine 관련 오류 | `build_exe.ps1` 6단계 `$PiArgs` 에 `"--collect-all", "PySide6"` 추가 후 재빌드 (용량 증가) |
| `Cannot delete ... dist` | 실행 중인 CommercialAreaAnalyzer.exe 와 dist 를 연 탐색기 창 닫기 |
| Inno Setup 을 찾을 수 없음 | `winget install JRSoftware.InnoSetup` 또는 `-IsccPath` 지정 |

---

## 9. 보안 설계

- **양자 내성 백업**: scrypt(N=2^17) 비밀번호 키 + ML-KEM-768(FIPS 203) 캡슐화 → HKDF-SHA3-256 → AES-256-GCM.
  비밀번호로 여는 파일이므로 실제 강도는 비밀번호와 AES-256 이 결정합니다 (ML-KEM 은 하이브리드 계층).
- **복원 정합성 검사**: 시그니처·헤더 → 래핑 키 인증(비밀번호 확인) → 본문 인증 태그 → SHA3-512 다이제스트·레코드 수 → 레코드별 SHA3-256. 하나라도 실패하면 DB 변경 없음.
- **API 키**: 지도 키·공공데이터 키 모두 디스크에는 DPAPI 암호문만 기록, 요청 URL 이 로그에 남을 때 키 값은 자동 마스킹, 실행 중에는 CryptProtectMemory 로 보호, 입력란은 붙여넣기 외 복사·IME 차단, 로그·오류 메시지 자동 마스킹, 지도 웹뷰는 디스크 캐시를 남기지 않는 비영구 프로필 사용.
- **업데이트 다운로드**: 지정 저장소의 GitHub 다운로드 주소만 허용, 리다이렉트 최종 서버 검증, SHA-256(제공 시)·크기 검증, 실행 전 Authenticode 서명 확인.

---

## 10. 라이선스와 출처

- 프로그램: `LICENSE.txt` 의 사용권 안내를 따릅니다. 문의: jksfire@naver.com
- Qt for Python (PySide6): LGPLv3 / 기타 라이브러리: 각 프로젝트의 오픈소스 라이선스
- 지도: © OpenStreetMap contributors, Esri, NAVER Cloud
- 공공데이터: 소상공인시장진흥공단 상가(상권)정보, 행정안전부 지방행정인허가, 서울특별시 서울시 상권분석서비스(서울열린데이터광장),
  국가데이터처 SGIS, 한국부동산원 R-ONE 상업용부동산 임대동향조사, 국토교통부 실거래가 (각 제공처 이용 조건, 공공누리 표시 준수)
- 시설 정보: © OpenStreetMap contributors (ODbL), Overpass API
- 아이콘: 이 프로젝트에서 직접 제작 (`tools\make_icon.py`)

---

## 11. 변경 이력

### 4.0.0 (2026-12-15)
- **상권 분석 필수 데이터 5개 영역**(analyzer_data) 기준으로 입력·분석 재설계 — 입력 25항목, 항목별 출처(자동/사용자/기본값) 기록
- 분석 엔진 v4: 5개 영역 × 20점, 손익분기점(BEP)·안전여유·매출 시나리오, 지표별 품질 기반 **데이터 신뢰도**, 미확보 지표 목록
- 권위 있는 공공 DB 연동: 서울시 상권분석서비스(9종), SGIS, R-ONE, 국토교통부 실거래가, 공공데이터포털 상가정보 반경 조회·인허가 API, OSM Overpass
- 상단 **[분석 지원 DB 업데이트]** 버튼 (버전 → 수정일시 → 무조건 다시 받기 순 판단), 공공데이터 API 키 설정 창
- **[공공데이터로 자동 채우기]** (서울 상권·SGIS·R-ONE·OSM)
- [분석 방법] 탭을 주제 목차 + 수직 스크롤 본문으로 개편, DB 업데이트·분석 결과 자동 반영 (analyzer_data 표·데이터 제공처 정리 포함)
- 보고서: 5개 영역 상세, BEP 차트, 필수 데이터 확보 현황, 사용한 DB, 주제별 분석 방법·근거·계산식 페이지 (PPTX 약 22장 / PDF 약 9~10쪽)
- 분석 이력 **인쇄·인쇄 미리보기**(목록 / 선택 건 상세), 상세 창 인쇄, CSV 에 영역별 점수·신뢰도·BEP 추가, 이력 표 신뢰도 열
- 모든 작업 종료 시 **작업 완료 보고** 창 → [확인] 시 진행률 0% 초기화·단계 표시 비움
- API 키 백업/복원에 공공데이터 키 포함 (v3 백업 호환), 자가 진단에 좌표 변환·분석 방법·인쇄 점검 추가

### 3.1.0 (2026-12-15)
- 실행 시 사용권 동의 창 (동의 외에는 실행 차단), 설치 화면 동의 페이지
- 프로그램 아이콘(투명 배경) 제작·적용, EXE·설치 파일 속성(`version_info.txt`) 적용
- 상단 우측 주황색 **[프로그램 업데이트]** 버튼 (GitHub Release/Tag 확인·다운로드·서명 확인)
- **[분석 방법]** 탭 신설, 보고서에 분석 절차·근거 데이터·계산식·평가 기준 페이지 추가 (PPTX 10장)
- 우측 하단 작업 진행률 표시부, 모든 장시간 작업에 단계별 진행률·경과 시간, CSV 적재 취소
- 모든 화면 배치를 `ui\*.ui` 로 분리
- 빌드: Python 3.15.3 격리 가상환경 (NuGet 공식 포터블 패키지), 패키지 버전 고정, `--selftest` 자동 검증 / Inno Setup 설치 파일
- 중복 실행 방지, 작업 표시줄 아이콘 지정

### 3.0.1
- `cryptography` → `pycryptodomex` 교체 (EXE 실행 시 `_rust` DLL 로드 오류 해결, 백업 형식 호환 유지)

### 3.0.0
- 화면 크기 자동 조정·스크롤, 분석자/의뢰인/분석 일시, 분석 이력 DB·검색, 양자 내성 백업·복원,
  API 키 보호, 백그라운드 처리, R-Tree 공간 인덱스, 보고서 재설계

### 2.x
- 최초 버전 (지도·인허가 개폐업률·PPTX/PDF 보고서)
