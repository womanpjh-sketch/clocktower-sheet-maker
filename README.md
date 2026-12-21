# 시계탑 캐릭터 시트 만들기

블러드 온 더 클락타워 스크립트(PDF 또는 공식 스크립트 툴 JSON)를 올리면 캐릭터를 골라
편집 가능한 PPTX 캐릭터 시트를 브라우저에서 만들어 주는 정적 웹사이트입니다. 서버 없이 GitHub Pages로 동작합니다.

## 구성
- `index.html`, `style.css`, `js/app.js` — 화면
- `js/script.js` — 스크립트 PDF/JSON에서 캐릭터 찾기
- `js/engine.js` — 배치 계산과 PPTX 쓰기
- `data/chars.json`, `data/icons/` — 「캐릭터 정리.pptx」에서 뽑은 캐릭터 문구(XML 그대로)와 아이콘
- `data/template.pptx` — 기준 시트 템플릿(캐릭터를 뺀 상태)
- `data/sig/` — 텔러 서명
- `vendor/` — JSZip, pdf.js

## 캐릭터 정리가 바뀌었을 때
`캐릭터 정리.pptx`를 풀어 둔 폴더에서 `python3 tools/build_data.py <풀어둔폴더> - - data` 를 실행하면
`data/chars.json`과 `data/icons/`가 다시 만들어집니다.

## 고친 뒤 올릴 때
`sh tools/bump.sh`로 파일 주소에 새 버전 번호를 붙이면, 방문자가 예전 파일을 캐시에서 쓰지 않아요.
