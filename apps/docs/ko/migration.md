# ExcelJS 마이그레이션

`@xcelljs/compat`은 ExcelJS 4.4.0의 API를 xcelljs로 구현한 호환 패키지입니다. 대부분의 코드는 import만
바꾸면 그대로 동작합니다.

```diff
-import ExcelJS from 'exceljs';
+import ExcelJS from '@xcelljs/compat';
```

`import { Workbook } from '@xcelljs/compat'` 형태도 사용할 수 있습니다. 패키지는
`npm install @xcelljs/compat`으로 설치합니다.

compat의 동작은 대부분 다음 두 가지 원칙으로 설명됩니다.

- **지원하지 않는 기능은 조용히 무시하지 않습니다.** 해당 멤버나 옵션의 이름이 담긴 오류를 발생시키고,
  워크북은 변경하지 않습니다.
- **ExcelJS의 잘못된 동작은 따르지 않습니다.** Excel에서 복구가 필요한 파일을 만들거나 원본 데이터를 잃는
  경우가 여기에 해당합니다.

- [시작하기 전에](#before-you-start)
- [import 변경](#changing-the-imports)
- [직접 수정할 코드](#what-to-change-by-hand)
- [지원하는 기능](#what-works)
- [지원하지 않는 기능](#what-it-refuses)
- [동작이 다른 부분](#what-behaves-differently)
- [ExcelJS로 만든 파일 점검](#files-exceljs-has-written)
- [xcelljs 코어로 전환하기](#on-to-xcelljs-itself)

## 시작하기 전에 {#before-you-start}

- **Node.js 22.13 이상**, 브라우저, Bun, Deno, 엣지 런타임 중 하나가 필요합니다. ESM 전용 패키지지만, 지원하는
  Node.js 버전에서는 CommonJS 코드에서도 `require`로 불러올 수 있습니다.
- **TypeScript를 쓴다면 5.7 이상이어야 하고, `moduleResolution` 설정도 확인하세요.** 패키지의
  `exports`를 인식하는 `node16`, `nodenext`, `bundler` 중 하나여야 합니다. 이전 방식인 `node10`에서는 모듈을 찾지
  못합니다.

## import 변경 {#changing-the-imports}

`@xcelljs/codemod`로 프로젝트 전체를 한 번에 바꿀 수 있습니다.

```bash
npx -p @xcelljs/codemod xcell-codemod src
npx -p @xcelljs/codemod xcell-codemod --check . # 파일을 수정하지 않고 확인만 한다. 바꿀 것이 있으면 종료 코드 1
```

`import`, `export … from`, `require`, `require.resolve`, `import()`, JSDoc 타입에 쓰인 패키지 이름만 바꾸며
나머지 코드는 건드리지 않습니다. 직접 확인해야 하는 부분은 수정하지 않고 줄 번호와 함께 알려 줍니다. 패키지
내부 경로(`exceljs/dist/es5`), 모킹(`jest.mock('exceljs')`), `declare module 'exceljs'`, 런타임에 조합하는
경로가 여기에 해당합니다. `package.json`은 직접 수정해야 합니다.

## 직접 수정할 코드 {#what-to-change-by-hand}

**반환 타입.** `writeBuffer()`는 ExcelJS처럼 Node.js에서는 `Buffer`를, 브라우저에서는 `Uint8Array`를 반환합니다.
타입은 두 경우 모두 `Uint8Array`입니다. TypeScript에서 `Buffer.from(bytes as ArrayBuffer)`는 컴파일되지 않으니 타입
단언을 빼고, `bytes.toString('base64')`를 호출하려면 `bytes as Buffer`로 지정하세요. `Blob`에는 `new Blob([bytes])`처럼
바로 넘길 수 있습니다.

**타입.** TypeScript 코드는 직접 만든 `interface`의 객체를 행으로 넘기는 경우까지 포함해 대부분 그대로 컴파일됩니다.
컴파일 오류가 나는 경우는 다음과 같습니다.

- `cell.row`와 `cell.col`은 `number`입니다. ExcelJS의 타입에는 `string`으로 적혀 있지만 실제 값은 숫자입니다.
  `parseInt(cell.row)`는 `cell.row`로 바꾸세요.
- 없을 수 있는 값은 타입에도 그렇게 적혀 있습니다. `getTable('x')`, 그림의 `range.tl`,
  `dataValidation.formulae`는 `undefined`일 수 있으므로 확인하거나 `!`를 붙여야 합니다.
- 스트림은 Node.js의 `Stream`이 아니라 `Readable`이나 `Writable`로 넘겨야 합니다.
- 스트리밍 writer의 시트는 `Worksheet`보다 메서드가 적은 `WorksheetWriter`입니다. 둘 다 받는 함수라면
  `Worksheet | WorksheetWriter`로 적으세요.
- `fillFormula`와 `definedNames.remove`에는 범위를 문자열로만 넘길 수 있고, 뷰의 `visibility`에는 임의의
  `string`이 아니라 정해진 세 가지 값만 넣을 수 있습니다.

**스타일.** ExcelJS처럼 `cell.font.bold = true`로 셀의 서식을 바로 고칠 수 있습니다. 단, **그 셀만** 바뀝니다.
ExcelJS에서는 같은 스타일 객체를 쓰는 셀이 모두 바뀌며, 파일을 읽은 뒤에는 서식이 같은 셀 전체가 여기에
해당합니다. 이 문제를 피하려고 스타일을 미리 복사해 두는 코드는 그대로 두어도 됩니다. [병합된 셀](#cells-and-styles)은
스타일을 공유합니다. 읽어 온 스타일에는 `structuredClone`을 쓸 수 없으니
`JSON.parse(JSON.stringify(cell.font))`로 복사하세요.

메모, 서식 있는 텍스트, 데이터 유효성 검사, 보기 설정, 필터도 같은 방식으로 고칠 수 있습니다. 변경 내용은 곧바로 시트에
반영되므로, 시트에 담을 수 없는 값은 그 줄에서 바로 오류가 납니다. ExcelJS와 다른 점은 세 가지입니다.

- **읽어 둔 객체는 만료될 수 있습니다.** 같은 곳을 다른 핸들로 바꾼 뒤 이전 객체를 수정하면 오류가 나므로 다시 읽으세요.
  반대로 **대입한 객체**는 복사되므로, 나중에 그 객체를 바꿔도 시트에는 반영되지 않습니다.
- **조건부 서식**은 `ws.conditionalFormattings`에 추가하거나 여기서 뺄 수 있습니다. 다른 서식보다 앞에 있는 서식의
  내용은 바꿀 수 없습니다. 규칙의 우선순위가 맨 뒤로 밀리기 때문입니다.
- **셀에서 읽은 `Date`**는 복사본입니다. `cell.value.setHours(0)`을 호출했다면 다시 대입하세요. 그림, 그리고 표와
  통합 문서의 모델은 읽기 전용입니다.

**객체 비교.** `ws.getCell('A1') === ws.getCell('A1')`은 false입니다. 셀과 행 객체는 특정 위치를 가리키는
핸들이며 호출할 때마다 새로 만들어집니다. 어느 핸들로 접근해도 내용은 같으므로, 객체 대신 주소를 비교하세요.

## 지원하는 기능 {#what-works}

| 영역        | 지원 범위                                                                                                                         |
| ----------- | --------------------------------------------------------------------------------------------------------------------------------- |
| 파일        | `xlsx.readFile`, `writeFile`, `load`, `read`, `write`, `writeBuffer`                                                              |
| 워크북      | 속성, 계산 속성, 보기, 정의된 이름, `eachSheet`, 시트 이름 변경, 삭제, 순서 변경(`ws.orderNo`). `model`은 읽기만 가능             |
| 워크시트    | 속성, 보기, 페이지 설정, 머리글과 바닥글, 페이지 나누기, 보호, 자동 필터. `model`은 읽을 수 있고, 새 시트에는 대입도 가능         |
| 행과 열     | 값, 크기, 숨기기, 그룹화, `eachRow`, `eachCell`, `spliceRows`, `spliceColumns`, `insertRow(s)`, `duplicateRow`, `row.splice`      |
| 셀          | 모든 값 유형, 스타일, 병합, 메모와 메모 상자, 하이퍼링크, 이름, 데이터 유효성 검사, 공유 수식과 배열 수식                         |
| 표          | 추가, 읽기, 이름 변경, 삭제, 행과 열, 요약 행과 머리글 행, 필터 단추, 스타일                                                      |
| 조건부 서식 | 추가, 읽기, 삭제. Excel 2010 규칙(`x14`)과 데이터 막대의 모든 옵션도 포함                                                         |
| 이미지      | 셀 위 배치, 시트 배경, 하이퍼링크                                                                                                 |
| CSV         | `readFile`, `writeFile`, `read`, `write`, `writeBuffer`와 `map`, `dateFormats`, `dateFormat`, `parserOptions`, `formatterOptions` |
| 스트리밍    | `stream.xlsx.WorkbookWriter`와 `stream.xlsx.WorkbookReader`                                                                       |

ExcelJS README의 예제가 compat에서도 동작하는지 테스트로 확인하고 있습니다.

## ExcelJS 자체 테스트 통과율 {#how-many-tests-of-exceljs-pass}

ExcelJS 4.4.0이 자기 자신을 검증하는 데 쓰는 테스트 가운데 203/269개(75.5%)를 compat이 통과합니다. ExcelJS는
모두 통과합니다. 공개 API가 아닌 ExcelJS 내부 클래스의 테스트 60개는 세지 않았습니다. 통과하지 못한 66개의 내용은
다음과 같습니다.

| 테스트 수 | 통과하지 못하는 이유                                                                                                                             |
| --------- | ------------------------------------------------------------------------------------------------------------------------------------------------ |
| 25        | compat이 값을 [거부](#what-it-refuses)합니다. ExcelJS는 버리거나 줄이거나, Excel이 복구해야 하는 상태로 저장합니다. 10개는 모두 -91도 회전입니다 |
| 21        | 값은 같지만 테스트가 같은 객체인지 비교합니다. `Date`, 열, 스타일이 해당합니다                                                                   |
| 9         | 똑같이 거부하지만 오류 메시지가 다릅니다                                                                                                         |
| 9         | [결과가 다릅니다](#what-behaves-differently). CSV의 날짜, 여섯 자리 색상 등입니다                                                                |
| 1         | 아직 지원하지 않습니다. 표 옮기기입니다                                                                                                          |
| 1         | ExcelJS의 내부 필드를 읽는 테스트입니다                                                                                                          |

테스트별 이유는
[`known-failures.json`](https://github.com/xcelljs/xcelljs/blob/main/scripts/exceljs-suite/known-failures.json)에
있고, PR마다 다시 실행합니다. 저장소에서 `pnpm exceljs:suite`로 직접 돌려 볼 수 있습니다.

## 지원하지 않는 기능 {#what-it-refuses}

**멤버.** 값을 읽거나 대입하면 오류가 발생합니다.

| 대상                 | 멤버                                                                                                                                               | 대안                                                                 |
| -------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------- |
| 워크북               | `model`·`media` 대입, `clearThemes`                                                                                                                | 필요한 속성만 수정하고 이미지는 `addImage`로 추가                    |
| 행                   | `destroy`, `getCellEx`                                                                                                                             | `ws.spliceRows`, `getCell`                                           |
| 셀                   | `destroy`, `unmerge`                                                                                                                               | `value`에 `null` 대입. 병합 해제는 `ws.unMergeCells`                 |
| `ws.pageSetup`       | `rowBreaks`, `colBreaks`                                                                                                                           | `row.addPageBreak()`                                                 |
| `wb.definedNames`    | `getMatrix`, `normaliseMatrix`                                                                                                                     | `getRanges`, `forEach`                                               |
| 표                   | `cacheState`, `store`, `load`, `validate`. `ref`, `tableRef`, `displayName`, `model` 대입. ExcelJS가 저장하지 않는 `rows`, `columns`, `style` 대입 | `commit()`과 행·열·이름·스타일 관련 멤버. 표의 위치는 바꿀 수 없음   |
| 표의 열              | `style` 대입                                                                                                                                       | `addTable`에서 열의 `style` 지정                                     |
| 스트리밍 쓰기        | `addStyles`, `addThemes`, `addOfficeRels`, `addContentTypes`, `addApp`, `addCore`, `addSharedStrings`, `addWorkbookRels`, `addWorkbook`            | 호출할 필요 없음. ExcelJS가 `commit()` 과정에서 내부적으로 쓰는 멤버 |
| 스트리밍 쓰기의 시트 | `destroy`, `model`, `stream`                                                                                                                       | `commit()`                                                           |
| 스트리밍 읽기        | `styles`, 그 시트의 `destroy`                                                                                                                      | 셀의 스타일(`styles: 'cache'`)                                       |

**옵션과 값.** 다음도 지원하지 않습니다.

- `addWorksheet`는 `properties`, `views`, `pageSetup`, `headerFooter`, `state` 옵션만 지원합니다. 다른 옵션을
  넘기면 오류가 발생합니다.
- `copy.model = { ...ws.model, name: 'copy' }`는 **새 시트**에만 쓸 수 있습니다. 이미 내용이 있는 시트이거나 모델에 모르는 항목이
  있으면 거부하며, 이때는 아무것도 쓰지 않습니다. `mergeCells`를 따로 넣지 않아도 병합이 복사되고, ExcelJS에서 사라지는
  페이지 나누기와 병합된 셀의 테두리도 그대로 옮겨집니다. `state`는 ExcelJS처럼 옮기지 않습니다. 표는 이름을 새로 지어야 합니다:
  `tables: ws.model.tables.map((t) => ({ ...t, name, displayName: name }))`.
- 표의 열보다 값이 많은 행과, 표의 첫 열 앞에 추가하는 열.
- 표의 요약 행이나 머리글 행을 켜고 끄면서 행이나 열도 바꾼 `commit()`, 열 삭제와 다른 변경을 함께 넣은 `commit()`.
  하나씩 나누어 저장하세요.
- `ws.addImage(id, 'B2')`처럼 셀 하나만 지정한 이미지. 이미지를 셀 하나에 배치하려면 `{ tl, ext }`를
  사용하세요. 범위로 지정할 때는 두 셀 이상이어야 합니다.
- 파일을 읽을 때 `maxRows`, `maxCols`, `base64`, `ignoreNodes`와 xcelljs 자체 옵션인 `limits`를 제외한 다른
  옵션.
- 스트리밍 쓰기에서 `addRow`의 행 스타일과 `zip` 옵션의 `comment`, `forceLocalTime`. ExcelJS와 마찬가지로 `addTable`, `addImage`, `spliceRows`는 없습니다.
- 스트리밍 읽기의 `sharedStrings: 'emit'`. 셀에 텍스트 대신 번호가 들어가는 옵션입니다. `'cache'`를 쓰세요.
- UTF-8이 아닌 `csv.readFile`과 `csv.writeFile`의 `encoding`.
- CSV의 `escapeFormulas`. xcelljs 코어에서만 지원합니다([사용 방법](#csv)).
- 파일에 저장할 수 없는 값. `NaN`과 `Infinity`, 유효하지 않은 `Date`, 32,767자를 넘거나 이모지 중간에서 잘린 문자열,
  31자를 넘는 시트 이름, JSON으로 바꿀 수 없는 객체(자기 자신을 참조하거나 `BigInt`가 든 객체)가 해당합니다.

**파일을 손상시키는 편집**도 오류로 처리합니다. ExcelJS는 이런 편집을 그대로 저장합니다. 서로 겹치는 병합,
배열 수식의 결과 범위 안에 값 쓰기, 표의 머리글 셀에 열 이름과 다른 값 쓰기, 수식에서 참조 중인 표 삭제,
괄호나 따옴표를 닫지 않은 수식이 여기에 해당합니다.

## 동작이 다른 부분 {#what-behaves-differently}

### 파일 입출력 {#files}

- **파일 경로는 파일 시스템이 있는 환경에서만 사용할 수 있습니다.** `readFile`과 `writeFile`, 이미지와 스트리밍
  쓰기의 `filename`, 스트리밍 읽기에 넘기는 경로가 모두 해당합니다. 브라우저에서 사용하면 오류가 발생하며, 대신
  쓸 수 있는 방법(바이트 배열이나 스트림)을 오류 메시지로 알려 줍니다.
- **저장에 실패해도 `writeFile`은 기존 파일을 지우지 않습니다.** 워크북을 저장할 수 없을 때 ExcelJS에서는 기존
  파일이 이미 비워진 상태가 됩니다.
- **`ignoreNodes`를 지정해도 내용을 버리지 않습니다.** 옵션은 받지만, 지정한 요소도 그대로 읽어 저장할 때
  보존합니다. ExcelJS는 이 요소를 저장하는 파일에서 빼 버립니다.
- **`addImage`는 `filename`의 파일을 바로 읽습니다.** 파일이 없으면 그 자리에서 오류가 발생합니다. ExcelJS는
  워크북을 저장할 때 읽습니다.

### 행, 열, 시트 {#rows-columns-and-sheets}

- **수식의 참조가 함께 갱신됩니다.** 행이나 열을 삽입, 삭제, splice하면 Excel과 똑같이 수식, 병합, 데이터
  유효성 검사, 조건부 서식, 메모, 하이퍼링크, 표, 이미지, 스파크라인, 정의된 이름이 새 위치에 맞게 바뀝니다.
  ExcelJS는 셀만 옮기므로 수식이 엉뚱한 셀을 참조하게 됩니다. splice 후에 수식을 직접 보정하는 코드가 있다면
  제거하세요.
- **시트 이름을 바꾸면 수식에 쓰인 이름도 바뀝니다.** 시트를 삭제하면 Excel처럼 `#REF!`가 됩니다. ExcelJS에서는
  존재하지 않는 시트를 계속 참조합니다.
- **숨긴 시트는 Excel에서도 숨겨진 채로 열립니다.** 숨긴 시트의 탭이 선택되어 있으면 Excel이 그 시트를 다시
  표시하거나, 보이는 시트와 그룹으로 묶어 함께 편집합니다. 그래서 저장할 때 다른 탭을 선택해 둡니다. 모든 시트를
  숨긴 워크북은 저장할 때 오류가 발생합니다. ExcelJS는 둘 다 처리하지 않습니다.
- **`ws.orderNo`를 바꾸면 탭이 바로 옮겨집니다.** 파일에 시트 위치로 저장되는 정보도 함께 바뀝니다. ExcelJS는 선택된
  탭의 위치를 고치지 않아서, Excel에서 시트 두 개가 함께 선택된 채로 열립니다.
- 아직 아무것도 하지 않은 시트의 `ws.columns`는 `null`이 아니라 `[]`입니다.

### 셀과 스타일 {#cells-and-styles}

- **`cell.font` 등은 셀에 직접 지정한 스타일만 반환합니다.** 워크북 기본값을 그대로 쓰는 속성은 파일에서 읽은
  셀이든 새로 만든 셀이든 `undefined`입니다.
- **공유 수식의 첫 셀은 다른 셀이 그 수식을 쓰는 동안 다른 수식이나 값으로 바꿀 수 없습니다.** ExcelJS는 쓰기를
  받아들인 뒤 저장할 때 오류를 냅니다.
- **색상은 파일에 저장되는 대로 여덟 자리입니다.** `argb: 'FF0000'`은 `FFFF0000`으로 저장하고, 읽을 때도 그렇게
  나옵니다. ExcelJS README에 나오는 일곱 자리 `FFC0000`은 Excel에 보이는 색 그대로 `FFFC0000`이 되고, 앞에 붙은 `#`은 떼어 냅니다. `red` 같은
  색 이름을 비롯한 다른 표기는 거부합니다.
- **텍스트에 든 제어 문자를 유지합니다.** ExcelJS는 지웁니다.
- **표의 머리글 행을 없애도 나머지 행은 제자리에 있습니다.** ExcelJS는 한 행씩 위로 옮깁니다.
- **데이터가 없는 표에는 빈 행이 하나 남습니다.** Excel과 같은 동작이며, ExcelJS가 저장한 빈 표는 Excel에서 열리지
  않습니다. 처음 추가한 행이 이 빈 행에 들어갑니다. 빈 행이 놓일 셀에 이미 값이 있으면 `addTable`에서 오류가 납니다.
- **표를 삭제해도 요약 행은 같은 셀을 계속 집계합니다.** Excel의 '범위로 변환'처럼 수식이 셀 주소로 바뀝니다.
  ExcelJS에서는 `#REF!`가 됩니다.
- **크기를 지정한 이미지는 한쪽 모서리만 셀에 고정됩니다.** `{ tl, ext }`로 넣은 이미지의 `editAs`는 파일에서 읽으면
  `oneCell`입니다.
- **데이터 막대는 지정한 대로 표시됩니다.** ExcelJS는 `negativeBarColorSameAsPositive: true`를 저장하지 않아서 Excel이 `false`로
  읽습니다. `minLength`와 `maxLength`는 0과 100일 때만 Excel이 그대로 쓰고, 다른 값은 어느 라이브러리로 저장했든 10과
  90으로 읽습니다.
- **조건부 서식의 `numFmt`**는 `{ id, formatCode }`가 아니라 `'0.00'` 같은 서식 코드로 읽힙니다.
- **열 전체에 지정한 조건부 서식은 셀 범위로 읽힙니다.** `A:A`는 `A1:A1048576`이 됩니다.
- **`row.font = …`는 이미 있는 셀에, `row.style = …`은 이후에 만드는 셀에만 적용됩니다.** ExcelJS와 같은
  동작이며 열도 마찬가지입니다.
- **셀 값으로 쓸 수 없는 객체는 JSON 문자열로 저장합니다.** ExcelJS와 같은 동작입니다. `cell.value = { num: 7 }`을
  대입하면 `{"num":7}`이라는 텍스트가 저장됩니다. compat에서는 대입한 직후부터 이 텍스트로 읽히지만, ExcelJS는
  파일을 다시 읽기 전까지 원래 객체를 반환합니다.
- **수식은 파일에 저장된 형태 그대로 반환합니다**(예: `_xlfn.XLOOKUP`). ExcelJS와 같은 동작입니다. xcelljs
  코어는 Excel 화면에 보이는 형태로 반환합니다.
- **`mergeCells`로 병합한 셀들은 스타일을 공유합니다.** ExcelJS와 같은 동작입니다. `A1:B1`을 병합한 뒤
  `B1.font = …`를 실행하면 `A1`도 바뀝니다. `mergeCellsWithoutStyle`로 병합했거나, 병합을 해제했거나, 파일에서
  읽은 병합 셀이라면 스타일을 공유하지 않습니다. `style` 전체를 대입한 셀도 공유에서 제외됩니다.
- **셀을 병합하거나 해제하면** 병합에 가려진 셀과, 공유하던 스타일이 삭제됩니다. ExcelJS와 같은 동작입니다.
  `cell.merge`로 병합 범위를 넓힐 때 새로 가려지는 셀도 삭제됩니다.

### 저장되는 파일 {#what-is-written}

- **지정하지 않은 정보는 저장하지 않습니다.** 작성자를 지정하지 않으면 ExcelJS는 "Unknown"이나 자기 이름을
  넣지만, compat은 비워 둡니다.
- **저장하기 전에 파일을 검사합니다.** Excel에서 복구가 필요하거나 일부 내용이 빠진 채 열릴 파일이면
  `writeBuffer`에서 `WriteError`가 발생합니다. 대부분은 원본 파일에 이미 있던 손상으로, ExcelJS라면 알리지 않고
  버리거나 그대로 저장했을 문제입니다. `writeBuffer({ check: 'fix' })`로 고칠 수 있는 문제를 자동으로
  고치거나, `skip`으로 특정 규칙을 건너뛸 수 있습니다. ExcelJS가 여기서 받는 옵션(`useStyles` 등)은 효과가
  없습니다.
- **직접 다루지 않는 내용도 보존합니다.** 원본 파일의 차트, 피벗 테이블, 매크로 등을 그대로 유지합니다.
- **조건부 서식의 우선순위는 추가한 순서대로 정해집니다.** `priority`를 직접 지정해도 반영되지 않습니다.
- **나란히 있는 셀에 같은 데이터 유효성 검사를 지정하면 범위 하나로 합쳐서 저장합니다.** ExcelJS와 같은
  동작입니다. 다만 ExcelJS는 `ISNUMBER(A7)`처럼 상대 참조가 있는 수식까지 합쳐서, 첫 셀을 뺀 나머지가 엉뚱한
  셀을 검사하게 됩니다. compat은 수식이 숫자, 직접 적은 목록, 절대 참조(`$A$1:$A$9`)일 때만 합치고, 이름이나
  함수가 들어간 수식을 비롯한 나머지는 셀마다 따로 저장합니다. Excel은 시트 하나에서 규칙을 65,534개까지
  읽으며, 저장하기 전의 시트에도 그보다 많이 넣을 수 없습니다. 셀이 아주 많다면
  `ws.dataValidations.add('B2:B20000', rule)`처럼 범위를 한 번에 지정하세요.

### CSV {#csv}

- **원본 텍스트를 유지합니다.** 숫자로 변환했다가 다시 저장해도 똑같은 필드만 숫자로 읽습니다. `007`, `2.50`,
  `true`, `2026-11-27`은 문자열로 남습니다. 날짜로 읽으려면 `dateFormats`를, 그 밖의 변환에는 `map`을
  사용하세요.
- **날짜가 실행 환경의 시간대에 따라 달라지지 않습니다.** 서울에서 ExcelJS로 `27/11/2026`을 읽으면 UTC 기준
  26일 오후 3시가 되지만, compat에서는 항상 27일입니다. 저장할 때 로컬 시각을 사용하려면 `dateUTC: false`를
  지정하세요.
- **Excel에서 바로 열 수 있는 형식으로 저장합니다.** BOM과 `\r\n`을 사용하고, 불리언은 `TRUE`와 `FALSE`, 날짜는
  `2026-11-27` 형식으로 씁니다.
- **따옴표가 제대로 닫히지 않으면 오류가 발생합니다.** ExcelJS와 같은 동작입니다. 오류 메시지에는 따옴표가 열린
  행 번호가 나옵니다. 0.2.0까지는 오류 없이 여러 행을 한 필드로 합쳐 읽었습니다. 따옴표 앞뒤의 공백도 ExcelJS처럼
  버리므로 `a, "b,c"`는 `a`와 `b,c`로 읽습니다. xcelljs 코어는 여는 따옴표 앞의 공백을 버리지 않습니다. compat과
  똑같이 읽으려면 `spaceBeforeQuote: true`를 지정하세요.
- **파일 맨 위의 빈 행을 유지합니다.** ExcelJS에서는 첫 번째 빈 행이 사라집니다.
- 외부에서 받은 값을 CSV로 저장한다면 xcelljs 코어를 사용하세요. 값이 수식으로 실행되는 것을 막을 수 있습니다.

```js
import { Workbook } from '@xcelljs/core';

const core = await Workbook.read(await wb.xlsx.writeBuffer());
const csv = core.sheet('Data').toCsv({ escapeFormulas: true });
```

- `csv.read`와 `csv.write`는 시트 전체를 메모리에 올립니다. 대용량 파일에는 `@xcelljs/core`의 `readCsvStream`과
  `CsvWriter`를 사용하세요.

### 스트리밍 {#streaming}

- **`await row.commit()`을 사용하면 메모리 사용량이 늘지 않습니다.** 출력 스트림이 행을 받을 때까지 기다리기
  때문입니다. `await` 없이 호출하면 ExcelJS와 똑같이 동작합니다.
- **오류는 늦어도 `await wb.commit()`에서 발생합니다.** 출력 스트림에서 난 오류도 포함됩니다.
- **시트는 한 번에 하나씩 순서대로 저장합니다.** 앞 시트가 끝나지 않은 상태에서 다음 시트에 추가한 행은
  메모리에 쌓이므로, 시트 하나를 마무리한 뒤 다음 시트를 시작하세요.
- **이미 커밋한 내용은 바꿀 수 없습니다.** 첫 행을 커밋한 뒤 보기나 열을 설정하거나, 커밋한 시트를 수정하려고
  하면 오류가 발생합니다. ExcelJS는 이런 변경을 알리지 않고 버립니다.
- `useStyles` 값과 관계없이 스타일은 항상 저장됩니다. `zip`의 `zlib`와 `store`는 받기만 하고 효과는 없습니다. 파일
  내용은 어느 쪽이든 같습니다.
- **`entry` 이벤트는 읽는 순서대로 발생합니다.** 파일에 들어 있는 순서가 아닙니다. `hyperlink` 이벤트의 `rId`는 읽으면서
  새로 붙인 값입니다.

## ExcelJS로 만든 파일 점검 {#files-exceljs-has-written}

ExcelJS로 만든 파일 중에는 Excel에서 열리지 않거나, 복구 메시지가 뜨거나, 일부 내용이 빠진 채 열리는 파일이
있습니다. CLI로 이런 파일을 찾을 수 있습니다.

```bash
npx -p @xcelljs/cli xcell validate book.xlsx another.xlsx
npx -p @xcelljs/cli xcell validate --fix book.xlsx -o fixed.xlsx # 고칠 수 있는 문제를 고친다
```

`--fix` 없이 실행하면 문제가 없을 때 0, 있을 때 1을 반환합니다. **`--fix`를 사용하면 해결하지 못한 문제가 종료
코드의 기준이 됩니다.** 문제를 모두 해결해 `fixed.xlsx`를 저장했으면 0, 해결하지 못한 문제가 있으면 파일을
저장하지 않고 1을 반환합니다. 명령이 잘못되었거나 파일을 읽고 쓰지 못한 경우는 모두 2입니다.

검사 규칙은 모두 Excel에서 실제로 확인한 것이며, `xcell validate --rules`로 볼 수 있습니다.

단, 검사로 찾을 수 없는 문제가 하나 있습니다. ExcelJS는 "굵게 해제"를 뜻하는 `<b val="0"/>`을 굵게로 잘못
읽습니다. 그래서 ExcelJS로 읽고 다시 저장한 파일은 원래 굵지 않던 텍스트가 굵게 바뀌어 있을 수 있습니다.

## xcelljs 코어로 전환하기 {#on-to-xcelljs-itself}

compat으로 시작한 뒤 원하는 시점에 xcelljs 코어로 옮겨 갈 수 있습니다. `wb.xcelljs`와 `ws.core`로 코어의
워크북과 시트에 접근할 수 있으므로 시트 단위로 조금씩 전환해도 됩니다.

`xcell-codemod --native src`는 양쪽에서 의미가 완전히 같은 호출(`new Workbook()`, `addWorksheet`, 이름으로 찾는
`getWorksheet`, `xlsx.writeBuffer()`)을 자동으로 바꿔 줍니다. 그 밖의 API를 사용하는 파일은 compat을 그대로
쓰도록 남겨 두고 해당 위치를 알려 줍니다. 이때 저장 결과는 Node.js에서도 `Uint8Array`이므로, `Buffer`의 기능이
필요하면 `Buffer.from(bytes)`로 바꾸세요.

가장 큰 차이는 셀입니다. 코어에서는 셀 값을 종류가 표시된 객체(`{ kind: 'number', value: 3 }`)로 읽고, 날짜를
쓸 때 시간대를 지정해야 하며, 스타일을 대입하면 기존 스타일에 병합됩니다. 자세한 내용은
[시작하기](guide/getting-started.md)와 한 페이지로 정리한 영문 가이드 [`llms.txt`](/llms.txt)를 참고하세요.
