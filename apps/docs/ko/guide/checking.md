# 파일 검사

## 편집할 때 {#while-you-edit}

Excel에서 복구 메시지가 뜰 만한 편집은 그 자리에서 오류가 발생합니다. 예제의 `ws`는 워크북의 시트입니다.

```ts
import { XcellError } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#refuse{ts}

`write`는 저장하기 전에 완성된 파일을 한 번 더 검사하고, 문제가 있으면 오류를 발생시킵니다. 대부분은 원본
파일에 이미 있던 문제입니다. `check` 옵션을 사용하면 해결 방법이 명확한 문제를 자동으로 고치거나, 문제를
보고만 받고 그대로 저장할 수 있습니다. 자세한 내용은
[`WriteOptions`](../api/interfaces/WriteOptions.md)를 참고하세요.

## 기존 파일 검사하기 {#any-file}

`validate`는 Excel 복구를 일으킨다고 알려진 문제를 찾습니다. 어떤 라이브러리로 만든 파일이든 검사할 수
있습니다. `bytes`는 파일 내용입니다.

```ts
import { validate } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/llms.integration.test.ts#check{ts}

결과가 빈 배열이면 알려진 문제가 없다는 뜻입니다. Excel에서 실제로 열어 본 결과는 아니므로 정상 동작을
보장하지는 않습니다. 검사 항목과 각 문제에 대한 Excel의 실제 반응은
[`RULES`](../api/variables/RULES.md)에서 볼 수 있습니다.

`inspect`는 파일에 어떤 내용이 들어 있는지 알려 줍니다.

```ts
import { inspect } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#inspect{ts}

두 기능 모두 [CLI](cli.md)로도 사용할 수 있습니다.
