<img src="apps/docs/public/logo.svg" alt="" width="72">

# xcelljs

[English](README.md) | 한국어

[![npm](https://img.shields.io/npm/v/@xcelljs/core)](https://www.npmjs.com/package/@xcelljs/core)
[![CI](https://github.com/xcelljs/xcelljs/actions/workflows/ci.yml/badge.svg)](https://github.com/xcelljs/xcelljs/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

**[문서](https://xcelljs.github.io/xcelljs/ko/)** · **[브라우저에서 써 보기](https://xcelljs.github.io/xcelljs/ko/demo)**

> [!NOTE]
> **초기 버전입니다.** 아직 실무에서 충분히 검증되지 않아 0.x로 배포합니다. xcelljs로 저장한 파일은 Mac용 Excel
> 16.118과 Windows용 Excel 2612 버전(빌드 20729.20116)에서 열어 확인했습니다. 실제 사용으로 검증되면 1.0.0을 배포할
> 예정이며, 그 전까지는 마이너 버전에서 API가 바뀔 수 있습니다.

**바꾼 곳만 바뀌는 Excel.** 워크북을 읽고, 쓰고, 편집하고, 스트리밍하는 TypeScript 라이브러리입니다.

**ExcelJS를 쓰고 계신가요?** `@xcelljs/compat`이 ExcelJS 4.4.0의 API를 제공하므로, 대부분의 코드는 import만 바꾸면
그대로 동작합니다. import를 자동으로 바꿔 주는 codemod도 있습니다. 자세한 내용은
[ExcelJS 마이그레이션](apps/docs/ko/migration.md)을 참고하세요.

- **Excel만, 제대로** — xlsx / xlsm / xltx / xltm, 그리고 CSV
- **데이터를 잃지 않습니다** — 모델에 없는 파트도 읽고 다시 쓸 때 그대로 남습니다
- **Excel이 복구해야 하는 파일을 쓰지 않습니다** — 쓰기 전에 검사합니다
- **스트리밍과 메모리 방식이 같은 모델을 씁니다** — 셀, 스타일, 참조를 똑같이 다룹니다. 다만 스트리밍은 앞으로만 가므로 이미 쓴 행을 고치거나 사이에 행을 넣을 수 없습니다
- **의존성 없음** — 함께 설치되는 패키지가 없습니다. `@xcelljs/compat`과 `@xcelljs/cli`도 `@xcelljs/core`만 사용합니다. `@xcelljs/codemod`만 예외로, 코드를 분석하는 데 TypeScript를 쓰는 개발용 도구입니다
- **다양한 실행 환경** — Node.js, Bun, Deno, 브라우저, 엣지 런타임
- **ExcelJS에서 옮겨 오기** — `@xcelljs/compat`으로 기존 코드를 그대로 쓰다가, 원할 때 새 API로 넘어갈 수 있습니다

## ExcelJS와 비교

|                                      | xcelljs                       | ExcelJS 4.4.0  |
| ------------------------------------ | ----------------------------- | -------------- |
| 편집 후 차트, 피벗 테이블, 매크로    | **보존**                      | 사라짐         |
| 겹치는 표처럼 파일을 망가뜨리는 편집 | 원인을 알려 주고 **거부**     | 그대로 저장    |
| 설치되는 패키지 수                   | **1개**                       | 193개          |
| 설치 용량                            | **1.6 MB**                    | 35 MB          |
| 브라우저 번들(gzip)                  | **165 KB** (읽기, 편집, 저장) | 248 KB         |
| 백만 행 스트리밍 쓰기                | **8.7초**, 메모리 193 MB      | 18.5초, 674 MB |
| 백만 행 스트리밍 읽기                | **8.7초**, 메모리 172 MB      | 12.0초, 341 MB |
| 날짜·서식 없이 10만 행 스트리밍 쓰기 | 0.76초, 메모리 109 MB         | 0.80초, 164 MB |
| 스타일이 많은 파일에서 셀 20개 수정  | **147 ms**                    | 262 ms         |
| 스타일이 많은 파일 새로 만들기       | 175 ms                        | 165 ms         |

시간과 메모리는 컴퓨터 한 대에서 측정한 값입니다. 측정 방법과 직접 실행하는 방법은
[벤치마크](apps/docs/ko/benchmarks.md)에 있습니다. 다만 ExcelJS는 오랫동안 실무에서 쓰였고, xcelljs는 아직 그렇지
않습니다.

## 설치

```bash
npm install @xcelljs/core
```

ESM 전용이며 Node.js 22.13 이상(22.x 또는 24 이상)이 필요합니다. 이 버전에서는 CommonJS 코드도 `require`로 불러올 수
있습니다.

## 사용법

```ts
import { Workbook } from '@xcelljs/core';

const wb = await Workbook.read(bytes); // Uint8Array, ArrayBuffer, Blob
const ws = wb.sheet('Sheet1')!;
ws.cell('A1').value = 'hello';
ws.cell('B2').style = { font: { bold: true } }; // B2만 바뀐다
ws.cell('C3').setDate(new Date(), 'local'); // 시간대는 늘 직접 정한다
ws.row(1).height = 24;
ws.column('B').width = 30; // 기존 <col> 범위를 나누고 나머지는 지킨다
ws.column('C').characters = 12; // Excel 대화상자에 보이는 너비(+0.71을 손으로 더하지 않는다)
ws.column('D').style = { numberFormat: 'yyyy-mm-dd' }; // D열에 새로 생기는 셀이 이 서식으로 시작한다
ws.merge('A1:C1'); // 겹치는 병합은 쓰지 않고 거부한다
ws.frozen = { rows: 1 }; // 머리글 행 고정
ws.autoFilter = 'A1:D20';
ws.cell('E1').hyperlink = { url: 'https://example.com', tooltip: 'Docs' };
ws.cell('A1').note = { text: 'Checked by finance', author: 'Kim' }; // Excel 메모
ws.cell('A1').note = {
  text: 'Pinned',
  visible: true,
  box: { locked: true, inset: '2mm' },
}; // 메모의 상자까지
ws.addImage({ data: logoPng, at: 'H2', width: 120 }); // at: 'H2:J8'이면 그 셀들에 맞춰 늘린다
ws.addImage({ data: logoPng, svg: logoSvg, at: 'H12' }); // Excel이 쓰는 방식대로 넣어, Excel은 SVG를 보여 준다
ws.images[0].link; // 워크북 밖의 파일에 연결된 그림일 때 있다(읽을 바이트는 없다)
ws.images[0].anchor; // 묶음 안의 그림이면 'group': 묶음의 앵커와 그 안의 자리
ws.cell('O1').formula = 'SORT(XLOOKUP(A2:A9, B:B, C:C))'; // Excel처럼 저장한다(_xlfn., 동적 배열)
ws.addDataValidation('F2:F100', { type: 'list', values: ['Yes', 'No'] });
ws.setDataValidation('F2', { type: 'list', values: ['Maybe'] }); // F2를 덮던 규칙을 바꾼다
ws.checkDataValidation({ type: 'whole', formula1: 1, formula2: 9 }); // 거부될 규칙인지 미리 묻는다
ws.addConditionalFormat('B2:B100', [
  {
    type: 'cellIs',
    operator: 'greaterThan',
    formula1: 100,
    style: { font: { bold: true } },
  },
  { type: 'dataBar', color: { rgb: 'FF638EC6' } },
]);
ws.addTable({ name: 'Sales', ref: 'H1:J20' }); // 열 이름은 머리글 셀에서 가져온다
ws.addTable({
  name: 'Totals',
  ref: 'L1:M21',
  totalsRow: true, // ref의 마지막 행. Excel의 "요약 행"과 같다
  columns: [
    { name: 'Item', totalsLabel: 'Total' },
    { name: 'Qty', totalsFunction: 'sum' }, // SUBTOTAL(109, Totals[Qty])
  ],
});
ws.renameTable('Sales', 'Revenue'); // 수식과 정의된 이름이 따라간다
ws.resizeTable('Revenue', 'H1:K30'); // 새 열의 이름은 머리글 셀이 정하고,
//                                      계산된 열은 새 행을 채우며,
//                                      요약 행은 마지막 행으로 간다
ws.renameTableColumn('Revenue', 'Column1', 'Qty'); // 머리글 셀도 따라간다
ws.setPageSetup({
  orientation: 'landscape',
  fitToPage: true,
  printTitles: { rows: '1' },
});
ws.setHeaderFooter({ oddFooter: '&CPage &P of &N' });
ws.protect({ password: 'secret', sort: true }); // Excel이 쓰는 솔트 SHA-512 해시
wb.defaultFont = { name: 'Arial', size: 10 };
const out = await wb.write(); // 건드리지 않은 파트는 바이트 그대로 복사한다
```

### 행과 열 넣고 빼기

```ts
const sheet = wb.sheet('Data')!;
sheet.insertRows(5, 2); // 옮겨진 셀을 가리키던 것이 모든 시트에서 따라간다
sheet.deleteRows(9); // 지운 셀의 참조는 Excel처럼 #REF!가 된다
sheet.insertColumns('C', 2); // 열도 같다. 너비도 함께 간다
sheet.deleteColumns(4);
sheet.insertCopiedRows(10, 3, 2); // 3~4행의 사본을 10행 앞에. 수식은 새 자리에서 읽는다(Excel의 "복사한 셀 삽입")
sheet.insertCopiedColumns('H', 'C');
```

<!-- #region row-edits -->

Excel에서 행이나 열을 삽입·삭제할 때와 똑같이 동작합니다. 다음 항목은 새 위치에 맞게 자동으로 갱신됩니다.

- 모든 시트의 **수식**, 정의된 이름, 병합, 자동 필터, 하이퍼링크, 메모, 이미지
- **데이터 유효성 검사**: 다른 시트의 목록을 읽는 드롭다운도 포함됩니다. 셀마다 참조가 달라지는 경우에는 규칙을
  나눕니다.
- **표**: 표 안에 삽입한 열은 표의 새 열(`Column1`, …)이 되고, 삭제한 열을 가리키던 참조는 `#REF!`가 됩니다.
- **조건부 서식**: `<extLst>`에 저장된 Excel 2010 규칙(`x14`)도 포함됩니다. 셀마다 참조가 달라지는 경우에는
  규칙을 나눕니다. `removeConditionalFormat`은 Excel 2010 규칙도 함께 삭제합니다.
- **스파크라인**과 스파크라인이 읽는 범위, 날짜 축. 읽을 셀이 모두 사라지면 빈 스파크라인으로 남습니다.
- 해당 시트를 참조하는 **차트**와 차트에 캐시된 데이터. 참조할 셀이 사라지면 `#REF!`가 됩니다.
- **피벗 테이블**: 원본 데이터 범위와, 시트에 배치된 피벗 테이블 및 페이지 필드의 위치. 캐시된 레코드는 피벗
  테이블을 새로 고칠 때까지 바뀌지 않습니다.
- **양식 컨트롤**(확인란, 드롭다운, 단추)과 연결된 셀
- **페이지 나누기, 보호된 범위, 오류 무시 설정**. 새로 삽입한 셀은 보호된 범위에는 포함되고, 오류 무시
  범위에서는 제외됩니다.

자동으로 갱신할 수 없는 항목이 있으면 원인을 알리는 오류가 발생하고, 시트는 바뀌지 않습니다. 다음과 같은
경우입니다.

- 슬라이서처럼 xcelljs가 지원하지 않는 요소가 `<extLst>`에 있는 경우
- Excel 2010 규칙이 있는 시트에서 조건부 서식을 나눠야 하는 경우(Excel에서도 허용하지 않습니다), 또는 조건부
  서식의 셀 범위나 임계값에 xcelljs가 지원하지 않는 마크업이 있는 경우
- 피벗 테이블 중간을 가르거나(Excel에서도 허용하지 않습니다) 여러 표를 한꺼번에 가르는 편집, 또는 페이지 필드의
  위치를 xcelljs가 알 수 없는 피벗 테이블이 있는 경우
- 시트 일부에만 적용된 페이지 나누기, 또는 xcelljs가 지원하지 않는 형태의 페이지 나누기·보호된 범위·오류 무시
  설정이 있는 경우
- xcelljs가 지원하지 않는 종류의 차트가 있는 경우

`insertCopiedRows`와 `insertCopiedColumns`는 다음 항목을 함께 복사합니다.

- 셀, 스타일, 병합, 행·열 속성, 하이퍼링크, 데이터 유효성 검사, 메모
- 조건부 서식과 연결된 Excel 2010 규칙. 복사된 규칙은 새 위치를 기준으로 계산되며 다른 규칙보다 먼저 적용됩니다.
  원래 규칙의 범위 안이나 바로 옆에 복사하면 새 규칙을 만들지 않고, 우선순위를 유지한 채 기존 규칙의 범위를
  넓힙니다.
- 복사하는 행이나 열에 걸쳐 있는 이미지, 도형, 그룹, 양식 컨트롤. 일부만 걸쳐 있어도 전체를 복사합니다.
- 복사하는 행이나 열에 그려진 스파크라인. 복사본은 별도의 그룹이 됩니다.
- 표. 전체를 복사하면 Excel처럼 새 이름(`Sales3`)이 붙은 표가 되고, 일부만 복사하면 일반 셀이 됩니다.

자동 필터나 보호된 범위 안에 복사하면 범위가 복사된 셀까지 넓어지지만, 오류 무시 범위는 넓어지지 않습니다.

복사할 행에 차트, 셀과 연결된 텍스트가 있는 도형, 셀을 따라 움직이지 않도록 설정한 이미지나 도형이 있으면
복사할 수 없습니다. 복사할 위치가 차트의 참조 범위 안이거나, 함께 복사되는 이미지나 도형의 중간인 경우도
마찬가지입니다. 원본 셀에 적용되지 않은 조건부 서식의 범위 안에 복사해서 그 서식이 복사된 셀까지 넓어지게 되는
경우도 허용하지 않습니다.

<!-- #endregion row-edits -->

### 시트 순서 바꾸기

```ts
wb.moveSheet('Summary', 0); // 첫 번째 탭. 자리는 0부터 센다
```

시트에 딸린 이름과 인쇄 영역, 창이 고른 탭도 시트를 따라갑니다. 여러 시트에 걸친 참조(`First:Last!A1`)의
앞뒤가 뒤집히는 이동은 거부합니다.

### 시트 복사하기

```ts
const copy = wb.copySheet('Data'); // 마지막 시트 "Data (2)". Excel의 이동/복사와 같은 이름이다
copy.cell('B1').formula; // 원본이 "Data!A1+A1"이면 "'Data (2)'!A1+A1"
wb.copySheet('Data', 'Spare'); // 이름을 직접 정해도 된다
```

<!-- #region sheet-copies -->

다음 항목이 함께 복사됩니다.

- 셀, 스타일, 병합, 행·열 속성, 보기 설정, 하이퍼링크, 메모, 데이터 유효성 검사, 조건부 서식, 페이지 설정
- 표. Excel처럼 새 이름(`Sales3`)이 붙고, 표를 참조하는 수식도 새 이름으로 바뀝니다.
- 이미지, 도형, 그룹. 이미지 데이터는 원본과 공유합니다.
- 차트와 피벗 테이블. 차트는 복사된 시트를 참조하고, 피벗 테이블은 원본과 같은 캐시를 사용합니다.
- 스파크라인. 원본 시트를 읽던 것은 복사된 시트를 읽습니다.
- 양식 컨트롤. 복사된 시트의 셀에 연결됩니다.
- 인쇄 영역을 비롯한 시트 범위의 정의된 이름, 그리고 해당 시트를 가리키는 통합 문서 범위의 이름

복사된 시트를 다시 복사하면 번호가 이어집니다(`Data (2)` 다음은 `Data (3)`). 다음 항목이 있는 시트는 아직 복사할
수 없습니다. 포함된 개체, ActiveX 컨트롤, 셀과 연결된 텍스트가 있는 도형, 다른 워크북의 값을 참조하는 차트,
슬라이서가 연결되었거나 같은 시트의 피벗 차트에서 사용하는 피벗 테이블입니다.

<!-- #endregion sheet-copies -->

### 스트리밍

```ts
import { WorkbookReader, WorkbookWriter } from '@xcelljs/core';

const writer = new WorkbookWriter(); // 글자를 셀에 바로 적어 메모리가 늘지 않는다
const done = writer.readable.pipeTo(destination); // 쓰는 동안 함께 읽어 가야 한다
const sheet = writer.addSheet('Data');
sheet.addTable({ name: 'Orders', ref: 'A1:B1001', columns: ['Name', 'Qty'] }); // 머리글 행은 알아서 쓴다
sheet.note('A1', 'Exported nightly'); // 커밋할 때까지 들고 있는다
for (const record of records) await sheet.addRow([record.name, record.qty]);
await writer.close();
await done;

const reader = await WorkbookReader.open(file); // Blob, File, 바이트, ReadableStream
for await (const row of reader.sheets[0].rows())
  console.log(row.number, row.cells);
const { merges, hyperlinks, dataValidations, tables, notes, images } =
  await reader.sheets[0].info();
```

### CSV

```ts
import { Workbook } from '@xcelljs/core';

// 다시 적었을 때 같은 글이 되는 필드만 숫자로 읽는다.
// 그래서 `007`, `12.50`, `=1+1`은 파일에 있던 글 그대로다.
const wb = Workbook.readCsv(bytes, { sheetName: 'Data' }); // 글자열도 된다
const wb949 = Workbook.readCsv(bytes, { encoding: 'cp949' }); // 주지 않으면 BOM, 그것도 없으면 UTF-8

const csv = wb.sheets[0].toCsv(); // Excel이 제대로 읽도록 BOM을 붙인 UTF-8
wb.sheets[0].toCsv({ encoding: 'utf-16le' }); // 탭으로 나눈다. Excel이 그래야 읽는다
wb.sheets[0].toCsv({ encoding: 'cp949' }); // 한국어 Windows가 읽는 인코딩. BOM 없음
wb.sheets[0].toCsvText({ escapeFormulas: true }); // 켜야 동작한다: `=1+1` 앞에 `'`를 붙인다
```

명령줄에서는 어느 쪽으로든 변환할 수 있습니다.

```bash
npx -p @xcelljs/cli xcell convert book.xlsx -o book.csv --encoding cp949
npx -p @xcelljs/cli xcell convert data.csv -o data.xlsx --sheet Data
npx -p @xcelljs/cli xcell convert book.xlsx -o book.csv --escape-formulas # `=1+1` 앞에 `'`를 붙인다
```

### 남이 만든 파일

파일의 내용은 만든 사람이 넣은 것입니다. xcelljs는 어떤 주소도 열지 않고 어떤 수식도 실행하지 않으며
값을 있는 그대로 건네줍니다. 그러니 셀 값, 시트 이름, 메모, 하이퍼링크를 사용자 입력처럼 다루세요.

- HTML에 넣기 전에 이스케이프하고, SQL에는 매개변수로 넘기세요.
- 하이퍼링크를 링크로 만들기 전에 스킴을 확인하세요(`javascript:`도 그대로 읽습니다). 서버가 그 주소를
  가져오기 전에는 호스트를 확인하세요.
- 누군가 Excel로 열 CSV라면 `escapeFormulas`를 켜세요. 코어와 `xcell convert`에는 있고
  [`@xcelljs/compat`에는 없습니다](SECURITY.md#what-comes-out).

업로드된 파일을 변환하는 서버는 보낸 사람을 대신해 일합니다. 누가 부르는지 확인하고(쿠키로 확인한다면
CSRF도), 요청 크기를 제한하고, 한도를 낮추세요. 기본 한도는 Excel이 만드는 가장 큰 파일에 맞춰져 있습니다.

```ts
const wb = await Workbook.read(upload, {
  limits: { maxTotalSize: 200 * 1024 ** 2, maxCells: 1_000_000 },
});
```

시간 제한은 없습니다. 워커에서 읽고, 너무 오래 걸리면 워커를 끝내세요. 모든 한도와 취약점 신고 방법은
[SECURITY.md](SECURITY.md)(영어)에 있습니다.

### ExcelJS에서 옮겨 오기

`@xcelljs/compat`은 코어 위에 ExcelJS API를 얹은 것이라 import 경로만 바꾸면 됩니다.

```js
import { Workbook } from '@xcelljs/compat';

const wb = new Workbook();
const ws = wb.addWorksheet('Data');
ws.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name' },
];
ws.addRow({ id: 1, name: 'Jo' });
const bytes = await wb.xlsx.writeBuffer(); // Node.js에서는 Buffer, 브라우저에서는 Uint8Array
```

ExcelJS 4.4.0의 자체 테스트 가운데 201/269개(74.7%)를 통과합니다. 21개는 값이 같은데 같은 객체인지를 비교하는
테스트이고, 24개는 compat이 거부하는 값을 씁니다. 나머지 내역과 직접 고칠 것, 아직 없는 것, 일부러 다르게 한 것은
[ExcelJS 마이그레이션](apps/docs/ko/migration.md)에 있습니다.

### 코딩 에이전트를 위해

[`llms.txt`](packages/xcelljs/llms.txt)가 패키지에 함께 들어 있습니다(`node_modules/@xcelljs/core/llms.txt`).
워크북을 만들고, 읽고, 고치고, 스트리밍하고, 검사하는 방법과 xcelljs가 예상과 다른 점을 담았습니다. 예제는
테스트가 실행합니다.

## 패키지

| 패키지                                 | 설명                               |
| -------------------------------------- | ---------------------------------- |
| [`@xcelljs/core`](packages/xcelljs)    | 코어 라이브러리                    |
| [`@xcelljs/cli`](packages/cli)         | `xcell` 명령: 살펴보기, 검증, 변환 |
| [`@xcelljs/compat`](packages/compat)   | ExcelJS 호환 API                   |
| [`@xcelljs/codemod`](packages/codemod) | ExcelJS import를 compat으로 변경   |

## xcelljs가 하지 않는 것

- **수식 계산.** 수식을 쓰고, 참조를 옮기고, Excel이 캐시해 둔 결과를 지키지만 계산하지는 않습니다.
- **렌더링**, 그리고 PDF·HTML이나 Word 같은 다른 문서 형식으로의 변환.
- **암호화된 파일 열기.** 언젠가 별도 플러그인이 될 수는 있습니다.
- **MCP 서버.** 에이전트에게는 좋은 타입과 `xcell` 명령이 더 도움이 됩니다.

차트, 피벗 테이블, 매크로는 보존하고 위에 적은 범위에서 편집을 따라가게 하지만, 새로 만들거나 실행하지는
않습니다.

## 로드맵

실제 사용으로 검증되면 1.0.0을 배포합니다. 파일에 문제가 생기면 [이슈로 알려 주세요](CONTRIBUTING.md).

1.0부터는 semver를 엄격히 지킵니다. 그 뒤에는 원하는 사람이 충분하면 옛 `.xls` 읽기(별도 패키지), 차트와
피벗 테이블 만들기, `.xlsb`나 `.ods`를 차례로 살펴봅니다.

## 기여하기

버그 신고에는 문제가 드러나는 파일과 코드가 필요합니다. [CONTRIBUTING.md](CONTRIBUTING.md)(영어)를 봐 주세요.

## 개발

```bash
pnpm install
pnpm check   # 포맷, 린트, 타입, 테스트
pnpm build
pnpm docs:dev   # 문서와 브라우저 데모: http://localhost:7175/xcelljs/
```

## 라이선스

[MIT](LICENSE). ExcelJS에서 온 것은 [NOTICE](NOTICE)에 적혀 있습니다.
