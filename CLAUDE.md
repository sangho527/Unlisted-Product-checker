# CLAUDE.md — Sales Channel Checker (판매채널 미노출 상품 점검)

> 이 파일은 Claude Code가 이 폴더에서 시작할 때 자동으로 읽습니다.
> 사용자는 비개발자입니다. **답은 한국어로, 결과부터 짧게.** 사용자가 무엇을 하면 되는지를 먼저 말해 주세요.

## 1. 이 도구는

- 목적: **판매중인데 플랫폼에서 고객에게 제대로 안 보이는 상품** 찾기 (검색 미노출, 셀메이트 재고는 있는데 플랫폼 옵션 품절 등)
- 지원 채널: **무신사, 29CM** (화면 맨 위 [판매채널]에서 선택). 앞으로 **지그재그 · 에이블리 · W컨셉 · KREAM** 확장 예정
- 배포: `SalesChannelChecker.exe` (GitHub Actions가 빌드). 현재 버전 **v16.2** (2026-11-04)
- 레포 이전 이름: `MUSINSA_Unlisted-Product-check` → 지금 `Unlisted-Product-checker`. 전체 설명 `README.md`, 버전별 변경 `CHANGELOG.md`, 사용자 설명서 `docs/사용법.txt`

## 2. 구조

| 경로 | 내용 |
|---|---|
| `app/gui.py`, `app/runner.py` | tkinter 화면, 실행 흐름, `--selftest` |
| `src/step*.py` | 무신사 단계별 처리 (매칭 → 옵션 판정 → 보고서) |
| `src/cm29_*.py` | 29CM 이름 매칭·검색 |
| `src/ui_search.py`, `src/search_check.py` | 크롬 자동 검색 (DevTools Protocol 직접 사용, 별도 드라이버 없음, 크롬 없으면 엣지). `retry_keyword`가 UNISEX 재검색 |
| `config.py` | 브랜드명·제외 규칙·수동 연결 (exe에선 `settings.json`이 덮어씀) |
| `sales_channel_checker.spec` | PyInstaller 빌드 설정 |
| `tests/` | 가짜 데이터(`make_fixture.py`) + 가짜 무신사/29CM 검색 서버(`mock_*.py`) |
| `.github/workflows/build-exe.yml` | main push 시 Windows 빌드 + exe 자체 점검 + zip 업로드 |

## 3. 실행 · 빌드 · 테스트

```bat
pip install -r requirements.txt
python app/gui.py                      REM 화면 실행
python app/runner.py --29cm "<29CM파일1.xlsx;29CM파일2.xlsx>" <셀메이트_재고목록.csv> [결과폴더] [--auto]
pip install pyinstaller && pyinstaller sales_channel_checker.spec   REM 직접 빌드
```
- 보통은 main에 push하면 GitHub Actions가 exe를 만들고 자체 점검까지 함 → Actions의 `SalesChannelChecker-windows` 아티팩트를 사용자에게 안내.
- 기능을 바꾸면 `tests/`의 가짜 데이터·가짜 검색 화면에도 사례를 넣어 자체 점검이 그 경우를 확인하게 함.

## 4. 꼭 지킬 규칙 (사용자가 정한 것)

- 입력: 무신사 = **재고 관리(v2)** 화면 복사본 + **셀메이트 재고목록 CSV**(`stk_stockList_*.csv`, cp949). 29CM = `29CM_옵션재고_일괄변경(파트너)` 파일 여러 개 + 셀메이트 CSV.
- **입력·결과 파일은 레포에 올리지 않음** (`data/`, `output/`, `*.xlsx`, `*.csv`는 .gitignore). 재고·원가 등 내부 데이터.
- 검색 노출 판정은 **실제 크롬으로 고객처럼** 검색창에 `브랜드명 + 상품명` 입력 → **결과 화면**의 카드(브랜드까지)로 판단. 페이지 제목의 "총 N건"은 믿지 않음. 미노출이면 화면 캡처를 `미노출_캡처/`에 저장하고 엑셀에 링크.
- 검색해서 안 나오면 **UNISEX·유니섹스를 빼고 한 번 더 검색** — 새로 추가하는 모든 채널에도 똑같이 적용 (`SEARCH_DROP_WORDS`).
- 컬러 묶음 표기(`_3COL`, `- 3COL` 등)·컬러명은 검색어에서 뺌. 같은 검색어는 한 번만 검색.
- 기본 브랜드 어반드레스. 셀메이트 코드 접두어 **AV(AD)=어반드레스, VV=비바셔스, ZD=젠더스트**. 지금은 ZD·VV 제외 (나중에 넣을 수 있게 설정으로).
- 무신사 풀필먼트(MFS, 무신사배송) 재고는 셀메이트 재고 없어도 정상. 무신사에 아예 없는 상품은 미발매로 보고 제외.
- 셀메이트 `(품절)`·`(이월)` 표시는 무시하고 **현재재고 수량**만 기준.

## 5. 작업 방식

- 버전은 결과 파일 기준 v16, v16.1 … 로 올리고 `CHANGELOG.md`(요청 → 반영 순서)와 README를 같이 고침.
- 커밋은 main에 바로 올려 왔음 (push하면 exe 빌드가 돌아감).
- 실제 무신사/29CM 전체 점검은 사용자가 PC에서 돌림 (판매중 1,000여 개 기준 40~60분).

## 6. 앞으로

- 지그재그 · 에이블리 · W컨셉 · KREAM 추가 (같은 방식: 셀메이트 대조 + 실제 검색 + 캡처 + UNISEX 재검색)
- 젠더스트(ZD)·비바셔스(VV) 상품도 점검하는 옵션 (사용자가 따로 얘기하기로 함)
