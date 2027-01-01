# 보안

## 취약점 신고 {#reporting-a-vulnerability}

취약점은 공개 이슈로 올리지 말고 비공개로 신고해 주세요. GitHub 저장소의 **Security** 탭에서 **Report a
vulnerability**를 선택하면 됩니다. 신고 내용은 공개되지 않습니다.

어떤 문제가 발생하는지, 사용한 버전과 런타임은 무엇인지 적고, 문제를 재현할 수 있는 최소한의 파일과 코드를
첨부해 주세요. 파일을 공유하기 어렵다면 그 사실과 함께 비슷한 파일을 만드는 방법을 알려 주세요.

xcelljs는 소수의 인원이 관리하고 있어 처리 기한을 약속드리기는 어렵습니다. 재현 여부를 알려 드리고, 문제를
수정한 뒤에 공개하며, 원하지 않으시는 경우를 제외하고 보안 권고문에 신고자 이름을 기재합니다.

1.0이 나오기 전까지는 최신 버전에만 보안 수정을 제공합니다.

## 취약점의 기준 {#what-counts}

xcelljs는 워크북을 신뢰할 수 없는 입력으로 간주합니다. 어떤 파일에서든 다음과 같은 일이 생기면 취약점입니다.

- 읽기, 검사, 편집, 저장이 끝나지 않거나, 프로세스가 종료되거나, 파일 크기와 설정한 한도에 비해 지나치게 많은
  시간이나 메모리를 사용하는 경우
- xcelljs가 외부 주소에 접속하거나, 코드를 실행하거나, 전달받지 않은 파일을 읽고 쓰는 경우
- 파일이나 호출하는 쪽에서 넘긴 텍스트가 출력 결과의 구조를 벗어나는 경우. 예를 들어 XML 마크업으로 해석되거나,
  패키지 밖을 가리키는 파트가 만들어지거나, `escapeFormulas`를 켰는데도 CSV에서 수식으로 실행되는 경우
- 파일에 포함된 제어 문자가 `xcell` 명령의 출력을 통해 터미널에서 실행되는 경우

다음은 취약점이 아닙니다.

- 손상되었거나 악의적인 파일을 읽을 때 오류가 발생하는 것. 의도한 동작입니다.
- 파일의 값을 그대로 반환하는 것. `javascript:` 하이퍼링크나, `escapeFormulas` 없이 CSV로 저장한 `=1+1` 셀이
  여기에 해당합니다.
- 매크로, 외부 링크, 포함된 개체가 저장 후에도 남아 있는 것. xcelljs는 직접 다루지 않는 내용을 보존할 뿐
  실행하지 않습니다.
- 시트 보호가 쉽게 해제되는 것. Excel에서도 시트 보호는 암호화가 아닙니다.

Excel에서 복구가 필요한 파일이 만들어지는 것은 중요한 버그이며, 공개 이슈로 알려 주시면 됩니다. **단, 위의 취약점
기준에도 해당한다면** 비공개로 신고해 주세요. 파일이나 호출하는 쪽의 텍스트 때문에 XML이 깨졌다면 복구 메시지는
증상일 뿐, 원인은 취약점일 수 있습니다. 판단하기 어려울 때도 비공개로 신고해 주세요.

## 외부에서 받은 파일을 안전하게 처리하기 {#using-xcelljs-on-files-you-did-not-write}

### 한도 낮추기 {#lower-the-limits}

기본 한도는 Excel로 만든 큰 파일도 읽을 수 있도록 넉넉하게 잡혀 있어, 서버에서 그대로 쓰기에는 안전하지
않습니다. 아래 예제의 `upload`는 업로드된 파일입니다.

| 한도                  | 기본값     | 제한 대상                                    |
| --------------------- | ---------- | -------------------------------------------- |
| `maxCells`            | 16,777,216 | `Workbook.read`로 읽는 셀 수(모든 시트 합계) |
| `maxRows`             | 1,048,576  | `Workbook.read`로 읽는 시트 하나의 행 수     |
| `maxRowCells`         | 16,384     | 행 하나의 셀 수                              |
| `maxTotalSize`        | 8 GiB      | 모든 파트의 압축 해제 후 크기 합계           |
| `maxEntrySize`        | 2 GiB      | 파트 하나의 압축 해제 후 크기                |
| `maxStreamSize`       | 1 GiB      | 입력으로 받은 `ReadableStream`의 크기        |
| `maxCompressionRatio` | 1,000      | 1 MiB를 넘는 파트의 압축률                   |
| `maxEntries`          | 100,000    | ZIP 파일에 포함된 항목 수                    |

```ts
const wb = await Workbook.read(upload, {
  limits: {
    maxCells: 1_000_000,
    maxEntrySize: 100 * 1024 ** 2,
    maxTotalSize: 200 * 1024 ** 2,
  },
});
```

`maxCells`에는 병합 범위와 공유 문자열이 포함되지 않습니다. 이런 데이터는 `maxEntrySize`로 제한하세요.
`WorkbookReader`에도 같은 옵션을 사용할 수 있지만, 한 행씩만 메모리에 두므로 셀과 행의 수는 제한하지 않습니다.
`@xcelljs/compat`에서는 `xlsx.load`, `read`, `readFile`의 옵션으로 지정하며, ExcelJS의 `maxRows`와 `maxCols`도 함께
쓸 수 있습니다. compat의 스트리밍 읽기와 `validate`, `inspect`, `xcell` 명령에는 한도를 바꾸는 옵션이 없으며 항상
기본값이 적용됩니다.

### 업로드된 파일을 변환하는 서버 {#a-server-that-converts-uploads}

- 요청한 사용자를 인증하세요. 쿠키로 인증한다면 CSRF 방어도 필요합니다.
- xcelljs에 파일을 넘기기 전에 요청 크기를 제한하세요.
- 메모리 한도를 설정한 워커나 별도 프로세스에서 파일을 읽고, 시간이 너무 오래 걸리면 강제로 종료하세요.
  xcelljs에는 시간제한 기능이 없으며, 진행 중인 읽기를 취소할 수 없습니다.

### 읽어 온 값 다루기 {#what-comes-out}

셀 값, 시트 이름, 메모, 하이퍼링크는 다른 사용자 입력과 똑같이 취급해야 합니다. HTML에 넣기 전에
이스케이프하고, SQL에는 바인딩 매개변수로 전달하세요. 하이퍼링크는 화면에 링크로 표시하거나 접속하기 전에
스킴과 호스트를 확인하세요.

Excel에서 열어 볼 CSV를 만들 때는 `escapeFormulas`를 켜세요. 코어의 `toCsv`, `toCsvText`, `CsvWriter`에서 사용할 수
있으며, `xcell convert`에서는 `--escape-formulas`로 지정합니다. **`@xcelljs/compat`은 이 옵션을 지원하지
않습니다.** 옵션을 넘기면 오류가 발생하고, 옵션 없이 저장하면 `=1+1` 같은 셀이 그대로 출력됩니다. compat을 쓰고
있다면 다음과 같이 코어로 CSV를 저장하세요.

```ts
import { Workbook } from '@xcelljs/core';

// `wb`는 @xcelljs/compat의 워크북
const core = await Workbook.read(await wb.xlsx.writeBuffer());
const csv = core.sheet('Data')!.toCsv({ escapeFormulas: true });
```

### 브라우저에서 사용하기 {#in-a-browser}

xcelljs는 `eval`, `new Function`, HTML 문자열을 삽입하는 API를 사용하지 않으므로 콘텐츠 보안 정책(CSP)을 완화할
필요가 없습니다. Trusted Types를 강제하는 `default-src 'none'; script-src 'self'` 정책을 적용한 Chromium의
페이지와 워커에서 동작을 확인했습니다.
