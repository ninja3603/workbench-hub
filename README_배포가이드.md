# WORKBENCH v2 — AI 시각화 · 오피스 · PC 실무 허브

## 1. 폴더 구성
- `index.html` : 웹 사이트 본체 (7개 대메뉴, 총 229종 수록, 다크/라이트 테마, 동적 SVG 엔진)
- `data/excel.json` : 엑셀 실무 기능 68종 (정규 62 + 3차 보강 6)
- `data/hwp.json` : 한글 실무 기능 65종 (정규 62 + 3차 보강 3)
- `data/windows.json` : 윈도우(PC) 실무 기능 50종 (정규 45 + 3차 보강 5)
- `data/bundle_office.js` : 로컬 `file://` 더블클릭 실행 및 웹서버 겸용 데이터 번들
- `build_data.py` : 추후 `.docx` 수정·추가 시 `data/*.json` 및 `bundle_office.js` 자동 재생성 스크립트
- `start_local_preview.bat` : 윈도우에서 더블클릭으로 `http://localhost:8080` 미리보기 실행

## 2. 즉시 실행 방법
1. **가장 간편한 실행:** 압축을 푼 뒤 `index.html`을 크롬/엣지로 바로 더블클릭합니다. (`bundle_office.js` 내장으로 CORS 오류 없이 즉시 작동)
2. **로컬 웹서버 실행:** `start_local_preview.bat`을 더블클릭하면 `http://localhost:8080`으로 자동 열립니다.

## 3. 무료 웹 사이트 배포 방법 (3분 완료)
### 방법 A. GitHub Pages (권장)
1. GitHub에 새 저장소(예: `workbench-hub`) 생성
2. 압축을 푼 폴더 안의 `index.html`과 `data/` 폴더를 그대로 업로드(Commit)
3. 저장소 상단 `Settings` → 좌측 `Pages` → Branch를 `main` / `/ (root)` 선택 후 `Save`
4. 1~2분 뒤 생성되는 `https://[아이디].github.io/workbench-hub/` 주소로 PC·모바일 어디서나 접속!

### 방법 B. Cloudflare Pages / Netlify Drop (회원가입 후 드래그&드롭)
1. `https://app.netlify.com/drop` 또는 Cloudflare Pages 접속
2. 압축 해제한 폴더 전체를 브라우저에 드래그&드롭하면 30초 만에 영구 URL 발급 완료

## 4. 추후 NotebookLM DOCX 업데이트 시 데이터 갱신
작업 폴더에 수정된 `.docx` 3종을 두고 터미널(또는 안티그래비티)에서 아래 명령만 1회 실행하세요.
```bash
python build_data.py
```
