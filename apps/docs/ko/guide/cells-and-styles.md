# 셀과 스타일

예제의 `wb`와 `ws`는 [시작하기](getting-started.md)에서처럼 워크북과 시트를 가리킵니다.

## 값 쓰기 {#setting-values}

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#values{ts}

`Date` 객체는 값으로 바로 대입할 수 없습니다. Excel 셀에 저장되는 날짜와 시각에는 시간대 정보가 없기
때문입니다. 대신 `setDate`를 사용해 `Date`를 어느 시간대 기준으로 변환할지 지정하세요.

## 값 읽기 {#reading-values}

`cell.value`는 객체입니다. `kind`로 값의 종류를 먼저 확인하세요.

| `kind`                        | 내용                                                                  |
| ----------------------------- | --------------------------------------------------------------------- |
| `empty`                       | 없음                                                                  |
| `number`, `string`, `boolean` | `value`                                                               |
| `date`                        | `value`(시간대가 없는 날짜와 시각). `toJsDate`로 `Date`로 변환합니다. |
| `error`                       | `#N/A` 같은 `code`                                                    |
| `richText`                    | `runs`. 구간마다 `text`와 글꼴이 있습니다.                            |
| `formula`                     | `formula`. 파일에 저장된 계산 결과가 있으면 `result`도 있습니다.      |

`cell.text`는 셀 값을 문자열로 반환합니다. 숫자 서식은 적용되지 않습니다.

다음은 시트 전체를 배열로 읽는 예제입니다. `bytes`는 파일 내용입니다.

```ts
import { Workbook, toJsDate } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/llms.integration.test.ts#read{ts}

## 스타일 {#styles}

스타일을 대입하면 기존 스타일에 병합되며, 해당 셀에만 적용됩니다.

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#styles{ts}

읽어 온 스타일은 수정할 수 없는 객체입니다. `cell.style.font.bold = true`처럼 속성을 직접 바꾸면 오류가
발생하므로, 위 예제처럼 새 값을 대입하세요.

행이나 열에 지정한 스타일은 그 안에 새로 만드는 셀에만 적용됩니다. 셀을 채우기 전에 먼저 지정하세요.

사용할 수 있는 전체 속성은 API 문서의 [Font](../api/interfaces/Font.md),
[Fill](../api/type-aliases/Fill.md), [Border](../api/interfaces/Border.md),
[Alignment](../api/interfaces/Alignment.md)에서 확인할 수 있습니다.
