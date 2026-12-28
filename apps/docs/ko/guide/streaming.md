# 대용량 파일

`Workbook`은 파일 전체를 메모리에 올립니다. 메모리에 올리기 부담스러운 파일은 `WorkbookWriter`와
`WorkbookReader`로 처리하세요. 한 행씩 처리하며, 처리가 끝난 행은 메모리에 남기지 않습니다.

## 쓰기 {#writing}

```ts
import { WorkbookWriter } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#write{ts}

**쓰기와 동시에 `writer.readable`을 읽어야 합니다.** 읽는 쪽 없이 `close()`를 await하면 영원히 끝나지
않습니다. `records`는 저장할 데이터로, 배열을 비롯해 반복할 수 있는 객체면 됩니다. Node.js에서는
`destination`에 `Writable.toWeb(createWriteStream('orders.xlsx'))`를 사용하세요.

행은 순서대로만 추가할 수 있고, 시트도 한 번에 하나씩 작성합니다. 다음 `addSheet`를 호출하기 전에
`await out.commit()`으로 현재 시트를 마무리하세요. 이미 쓴 행은 수정할 수 없고, 그 앞에 다른 행을 끼워 넣을
수도 없습니다. 틀 고정이나 열 너비 같은 시트 설정은 첫 행을 쓰기 전에 지정해야 합니다.

## 읽기 {#reading}

```ts
import { WorkbookReader } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#rows-of{ts}

`file`은 브라우저에서 선택한 파일처럼 `Blob`이나 `File` 객체입니다. Node.js에서는 `node:fs`의
`await openAsBlob('orders.xlsx')`를 사용하면 파일 전체를 메모리에 올리지 않고 필요한 부분만 읽습니다.

## 메모리에 남는 데이터 {#what-stays-in-memory}

- **`ReadableStream`으로 읽을 때**: 압축된 파일 전체가 메모리에 올라갑니다. `Blob`이나 `File`을 넘기면 피할
  수 있습니다.
- **모든 읽기**: 공유 문자열과 스타일이 남습니다. 서로 다른 문자열이 수백만 개라면 그만큼 메모리를
  사용합니다.
- **쓰기**: 스타일은 계속 남고, 메모·링크·이미지는 시트를 커밋할 때까지 남습니다. `sharedStrings: true`로
  설정하면 서로 다른 문자열도 모두 남습니다.

백만 행을 처리한 결과는 [벤치마크](../benchmarks.md)에서 확인할 수 있습니다.
