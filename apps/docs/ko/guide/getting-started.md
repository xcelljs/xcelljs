# 시작하기

<!--@include: ../status.md-->

xcelljs는 Excel 워크북(`.xlsx`, `.xlsm`, `.xltx`, `.xltm`)과 CSV를 다루는 TypeScript 라이브러리입니다.
ESM 전용이며 Node.js 22.13 이상(22.x 또는 24 이상), Bun, Deno, 브라우저, 엣지 런타임에서 사용할 수
있습니다.

## 설치 {#install}

```bash
npm install @xcelljs/core
```

`pnpm add`, `yarn add`, `bun add`로도 설치할 수 있습니다. Deno에서는 `npm:@xcelljs/core`로 불러오세요.

## 워크북 만들기 {#make-a-workbook}

```ts
import { Workbook } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/llms.integration.test.ts#create{ts}

xcelljs는 파일 시스템에 직접 접근하지 않습니다. `write`는 바이트 배열을 반환하고, `read`는 바이트 배열을
입력으로 받습니다. Node.js에서는 `node:fs/promises`의 `writeFile('report.xlsx', bytes)`로 저장하고,
브라우저에서는 `Blob`으로 감싸 내려받게 하면 됩니다.

## 기존 파일 편집하기 {#change-a-file}

기존 파일을 수정할 때는 값만 꺼내 새 워크북에 옮기지 말고, 파일을 읽어 필요한 부분만 바꾼 뒤 다시
저장하세요. 그래야 차트나 매크로처럼 xcelljs가 직접 다루지 않는 내용도 보존됩니다. 아래 예제의 `bytes`는
파일 내용으로, Node.js라면 `readFile('report.xlsx')`로 얻을 수 있습니다.

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#edit{ts}

## 알아 두면 좋은 점 {#things-to-know}

- **셀 값은 `kind` 속성이 있는 객체입니다.** 숫자 3은 `{ kind: 'number', value: 3 }`으로 읽힙니다. 자세한
  내용은 [셀과 스타일](cells-and-styles.md)을 참고하세요.
- **행과 열 번호는 1부터 시작합니다.** `ws.cell('B2')`와 `ws.cell(2, 2)`는 같은 셀입니다.
- **수식은 저장만 하고 계산하지 않습니다.** 계산은 Excel이 파일을 열 때 합니다.
- **안전하게 처리할 수 없는 작업은 실행하지 않습니다.** 원인이 담긴
  [`XcellError`](../api/classes/XcellError.md)가 발생하고, 워크북은 바뀌지 않습니다.

수식 계산, 화면 렌더링, PDF·HTML 변환, 암호화된 파일 열기는 지원하지 않습니다. `.xls`, `.xlsb`, `.ods`
형식도 읽을 수 없습니다. 차트와 피벗 테이블은 기존 파일에 있는 것을 보존할 뿐, 새로 만들 수는 없습니다.
