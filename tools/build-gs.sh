#!/bin/sh
# js/pptx-builder.js → apps-script/PptxBuilder.gs (Apps Script에 그대로 붙여넣는 파일)
cd "$(dirname "$0")/.."
{ echo "// 자동 생성 파일 — js/pptx-builder.js 를 고친 뒤 tools/build-gs.sh 로 다시 만드세요."
  echo "// Apps Script 편집기에서 + → 스크립트 → 이름 'PptxBuilder' 로 만들고 이 내용을 붙여넣습니다."
  cat js/pptx-builder.js; } > apps-script/PptxBuilder.gs
