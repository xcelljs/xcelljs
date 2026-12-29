# CSV

## 파일 전체 처리하기 {#a-whole-file}

예제의 `wb`는 `Data` 시트가 있는 워크북입니다.

```ts
import { Workbook } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#csv{ts}

`toCsv`는 바이트 배열을, `toCsvText`는 문자열을 반환합니다. 바이트 배열의 기본 인코딩은 BOM이 붙은
UTF-8입니다. BOM이 없으면 Excel에서 한글 같은 비ASCII 문자가 깨질 수 있습니다. BOM이 필요 없다면
`bom: false`로 설정하세요.

**CSV를 읽을 때 원본 텍스트가 달라지지 않습니다.** 숫자로 변환했다가 다시 저장해도 똑같은 필드만 숫자로
읽습니다. `007`, `12.50`, `=1+1`은 문자열로 유지됩니다.

**따옴표가 제대로 닫히지 않으면 오류가 발생합니다.** 그대로 읽으면 뒤에 오는 행들이 한 필드로 합쳐지기
때문입니다. 오류 메시지에는 따옴표가 열린 행과 필드의 번호가 나옵니다. 행 번호는 읽은 순서대로 셉니다. 줄바꿈이
들어 있는 필드도 한 행에 속하고, `sep=` 줄은 세지 않습니다. 닫는 따옴표 뒤의 공백은 버리므로 `"A" ,b`는 `A`와
`b`로 읽습니다. `5" pipe`처럼 따옴표로 시작하지 않은 필드의 `"`는 일반 문자이고, `quote: false`로 설정하면 모든
`"`를 일반 문자로 읽습니다.

**쉼표 뒤에 공백을 넣은 파일은 `spaceBeforeQuote: true`로 읽으세요.** `a, "b,c"`를 `a`와 `b,c`로 읽습니다. 이
옵션이 없으면 공백으로 시작하는 필드의 따옴표를 일반 문자로 보므로 필드가 세 개로 나뉩니다. `a, b`처럼 따옴표가
없는 필드의 공백은 옵션과 관계없이 유지됩니다.

**외부에서 받은 값을 CSV로 저장할 때는 `escapeFormulas`를 켜세요.** Excel은 `=1+1` 같은 필드를 수식으로
실행합니다. 이 옵션을 켜면 필드 앞에 `'`를 붙여 실행을 막습니다.

UTF-8 이외의 인코딩도 지원합니다.

- `encoding: 'cp949'`: 한국어 Windows에서 쓰는 인코딩입니다. 파일에 BOM이 없으므로 다시 읽을 때도 `cp949`를
  지정해야 합니다.
- `encoding: 'utf-16le'`: Excel이 인식할 수 있도록 BOM을 붙이고 필드를 탭으로 구분합니다.

## 한 행씩 처리하기 {#a-row-at-a-time}

```ts
import { CsvWriter, readCsvStream } from '@xcelljs/core';
```

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#csv-stream{ts}

`input`에는 문자열, 바이트 배열, `Blob`, 스트림을 사용할 수 있습니다. `destination`은 출력할
`WritableStream`이며, Node.js에서는 `Writable.toWeb(createWriteStream('data.csv'))`를 사용합니다. 워크북
스트리밍과 마찬가지로 쓰기와 동시에 `writer.readable`을 읽어야 합니다.

코드를 작성하지 않고 변환하려면 [CLI](cli.md)를 사용하세요.
