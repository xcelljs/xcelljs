---
layout: home
title: xcelljs
titleTemplate: 원본을 지키는 Excel 라이브러리
hero:
  name: xcelljs
  text: 원본을 망가뜨리지 않는 Excel 라이브러리
  tagline: TypeScript로 .xlsx와 CSV 파일을 읽고, 편집하고, 저장하세요. 의존성이 없고, ExcelJS 코드도 쉽게 옮길 수 있습니다.
  image:
    src: /logo.svg
    alt: ''
  actions:
    - theme: brand
      text: 시작하기
      link: /ko/guide/getting-started
    - theme: alt
      text: ExcelJS 마이그레이션
      link: /ko/migration
    - theme: alt
      text: 데모 써 보기
      link: /ko/demo
features:
  - title: ExcelJS 호환
    details: compat 패키지가 ExcelJS API를 제공합니다. 대부분의 코드는 import만 바꾸면 되고, 이 작업도 codemod가 대신합니다.
    link: /ko/migration
    linkText: ExcelJS 마이그레이션
  - title: 원본 내용 보존
    details: 차트, 피벗 테이블, 매크로처럼 직접 다루지 않는 내용도 편집 후에 그대로 남습니다.
  - title: 참조 자동 갱신
    details: 행이나 열을 넣고 빼면 모든 시트의 수식, 정의된 이름, 표, 차트가 새 위치에 맞게 바뀝니다.
  - title: 복구 메시지 없는 파일
    details: Excel에서 복구 메시지가 뜰 만한 편집은 미리 막고, 원인을 오류로 알려 줍니다.
  - title: 대용량 파일 처리
    details: 백만 행짜리 파일도 한 행씩 읽고 씁니다. 셀과 스타일을 다루는 방법은 일반 모드와 같습니다.
  - title: 다양한 실행 환경
    details: Node.js, Bun, Deno, 브라우저, 엣지 런타임에서 추가 의존성 없이 동작합니다.
---
