/** Everything the demo says, in one language. */
export interface Words {
  readonly drop: string;
  readonly choose: string;
  readonly samples: string;
  readonly noSamples: string;
  readonly notForExcel: string;
  readonly privacy: string;
  readonly cannotFetch: (name: string) => string;
  readonly tabs: {
    readonly parts: string;
    readonly rels: string;
    readonly check: string;
    readonly roundtrip: string;
  };
  readonly file: string;
  readonly size: string;
  readonly openedIn: string;
  readonly noIssues: string;
  readonly errors: (count: number) => string;
  readonly warnings: (count: number) => string;
  readonly part: string;
  readonly contentType: string;
  readonly noContentType: string;
  readonly compressed: string;
  readonly stored: string;
  readonly selectPart: string;
  readonly tooLarge: string;
  readonly truncated: string;
  readonly notWellFormed: (message: string) => string;
  readonly firstBytes: (shown: number, total: number) => string;
  readonly wholePackage: string;
  readonly relationships: (count: number) => string;
  readonly noRelationships: string;
  readonly type: string;
  readonly target: string;
  readonly external: string;
  readonly missing: string;
  readonly allResolves: string;
  readonly roundTripIntro: string;
  readonly runRoundTrip: string;
  readonly wrote: (output: string, time: string, input: string) => string;
  readonly sameOrder: (count: number) => string;
  readonly sameOrderTypesFirst: (count: number) => string;
  readonly before: string;
  readonly after: string;
  readonly sameBytes: string;
  readonly sameContent: (count: number) => string;
  readonly deterministic: string;
  readonly manualCheck: string;
  readonly manualCheckIntro: string;
  readonly download: (name: string) => string;
  /** The files to open in Excel, by the suffix each is saved with. */
  readonly variants: Readonly<
    Record<
      VariantName,
      { readonly title: string; readonly description: string }
    >
  >;
}

export type VariantName =
  | '1-roundtrip'
  | '2-part-added'
  | '3-rels-rewritten'
  | '4-cells-edited'
  | '5-rows-columns';

export const ENGLISH: Words = {
  drop: 'Drop an Excel workbook here',
  choose: 'or click to choose a file (.xlsx, .xlsm, .xltx, .xltm)',
  samples: 'Or try a sample:',
  noSamples: 'Samples are unavailable.',
  notForExcel: 'not for Excel',
  privacy: 'Everything runs in this tab. Your file is never uploaded anywhere.',
  cannotFetch: (name) => `Could not fetch ${name}`,
  tabs: {
    parts: 'Parts',
    rels: 'Relationships',
    check: 'Check',
    roundtrip: 'Round-trip',
  },
  file: 'File',
  size: 'Size',
  openedIn: 'Opened in',
  noIssues: 'No issues',
  errors: (count) => `${count} error(s)`,
  warnings: (count) => `${count} warning(s)`,
  part: 'Part',
  contentType: 'Content type',
  noContentType: 'no content type',
  compressed: 'Compressed',
  stored: 'not compressed',
  selectPart: 'Select a part to preview it.',
  tooLarge: 'Too large to preview.',
  truncated: 'Preview truncated.',
  notWellFormed: (message) => `Not well-formed: ${message}`,
  firstBytes: (shown, total) => `Showing the first ${shown} of ${total} bytes.`,
  wholePackage: '/ (package)',
  relationships: (count) => `${count} relationship(s)`,
  noRelationships: 'No relationship parts.',
  type: 'Type',
  target: 'Target',
  external: 'external',
  missing: 'missing',
  allResolves:
    'Every part has a content type and every internal relationship resolves.',
  roundTripIntro:
    'Writes the package back with xcelljs, reopens the result and compares it with the original. Unmodified parts must come back with the same compressed bytes and in the same order.',
  runRoundTrip: 'Run round-trip',
  wrote: (output, time, input) =>
    `Wrote ${output} in ${time} (input ${input}).`,
  sameOrder: (count) => `Same ${count} ZIP entries in the same order`,
  sameOrderTypesFirst: (count) =>
    `Same ${count} ZIP entries in the same order ([Content_Types].xml moved to the front)`,
  before: 'before',
  after: 'after',
  sameBytes: 'Compressed bytes copied verbatim for every entry',
  sameContent: (count) =>
    `Decompressed content identical for all ${count} parts (CRC-32 verified)`,
  deterministic: 'Deterministic: writing twice gives identical bytes',
  manualCheck: 'See for yourself in Excel',
  manualCheckIntro:
    'Open each one in Excel. None of them should trigger a repair prompt.',
  download: (name) => `Download ${name}`,
  variants: {
    '1-roundtrip': {
      title: 'Unmodified round-trip',
      description: 'Written back without changes. Every entry is a raw copy.',
    },
    '2-part-added': {
      title: 'Part added',
      description:
        'Adds /xcelljs/test.xml, so [Content_Types].xml is regenerated. calcChain is dropped as stale.',
    },
    '3-rels-rewritten': {
      title: 'Relationships rewritten',
      description:
        'Removes /docProps/app.xml, so _rels/.rels and the content types are rewritten.',
    },
    '4-cells-edited': {
      title: 'Cells edited',
      description:
        'Edits the first sheet: overwrites a number, adds text (bold), a number, a date, a boolean and a formula below the data. Only that sheet, styles, shared strings and workbook change.',
    },
    '5-rows-columns': {
      title: 'Rows and columns',
      description:
        'Widens column B (splitting an existing range), hides C, gives D a date format and types a date into it, and below the data sets a 40pt row and a grouped (outline) pair of rows.',
    },
  },
};

export const KOREAN: Words = {
  drop: 'Excel 파일을 여기에 끌어다 놓으세요',
  choose: '클릭해서 고를 수도 있습니다 (.xlsx, .xlsm, .xltx, .xltm)',
  samples: '샘플로 해 보기:',
  noSamples: '샘플을 불러오지 못했습니다.',
  notForExcel: 'Excel에서 안 열림',
  privacy:
    '모든 처리는 브라우저 안에서 끝나며, 파일은 어디로도 전송되지 않습니다.',
  cannotFetch: (name) => `${name} 파일을 불러오지 못했습니다`,
  tabs: {
    parts: '파트',
    rels: '관계',
    check: '검사',
    roundtrip: '다시 쓰기',
  },
  file: '파일',
  size: '크기',
  openedIn: '여는 데 걸린 시간',
  noIssues: '문제 없음',
  errors: (count) => `오류 ${count}개`,
  warnings: (count) => `경고 ${count}개`,
  part: '파트',
  contentType: '콘텐츠 타입',
  noContentType: '콘텐츠 타입 없음',
  compressed: '압축 크기',
  stored: '압축 안 함',
  selectPart: '파트를 선택하면 내용이 표시됩니다.',
  tooLarge: '파일이 너무 커서 미리 볼 수 없습니다.',
  truncated: '내용이 길어 일부만 표시했습니다.',
  notWellFormed: (message) => `XML 문법 오류: ${message}`,
  firstBytes: (shown, total) =>
    `${total}바이트 중 앞 ${shown}바이트만 표시했습니다.`,
  wholePackage: '/ (패키지)',
  relationships: (count) => `관계 ${count}개`,
  noRelationships: '관계 파트가 없습니다.',
  type: '타입',
  target: '대상',
  external: '외부',
  missing: '없음',
  allResolves:
    '모든 파트에 콘텐츠 타입이 있고, 내부 관계가 가리키는 대상도 모두 있습니다.',
  roundTripIntro:
    'xcelljs로 파일을 다시 쓴 뒤 원본과 비교합니다. 수정하지 않은 파트는 순서는 물론 압축된 바이트까지 원본과 같아야 합니다.',
  runRoundTrip: '실행',
  wrote: (output, time, input) =>
    `${time} 만에 ${output}를 썼습니다(원본 ${input}).`,
  sameOrder: (count) => `ZIP 항목 ${count}개의 구성과 순서가 같음`,
  sameOrderTypesFirst: (count) =>
    `ZIP 항목 ${count}개의 구성과 순서가 같음([Content_Types].xml만 맨 앞으로 이동)`,
  before: '원본',
  after: '결과',
  sameBytes: '모든 항목의 압축된 바이트가 원본과 같음',
  sameContent: (count) =>
    `파트 ${count}개의 내용이 모두 원본과 같음(CRC-32 확인)`,
  deterministic: '두 번 써도 결과가 바이트 단위로 같음',
  manualCheck: 'Excel에서 직접 확인하기',
  manualCheckIntro:
    '파일을 내려받아 Excel로 열어 보세요. 복구 메시지가 뜨지 않아야 정상입니다.',
  download: (name) => `${name} 내려받기`,
  variants: {
    '1-roundtrip': {
      title: '그대로 다시 쓰기',
      description:
        '아무것도 수정하지 않고 다시 씁니다. 모든 항목을 압축된 채로 복사합니다.',
    },
    '2-part-added': {
      title: '파트 추가',
      description:
        '/xcelljs/test.xml을 추가합니다. [Content_Types].xml이 다시 만들어지고, 더는 맞지 않는 calcChain은 빠집니다.',
    },
    '3-rels-rewritten': {
      title: '관계 수정',
      description:
        '/docProps/app.xml을 삭제합니다. _rels/.rels와 콘텐츠 타입이 다시 쓰입니다.',
    },
    '4-cells-edited': {
      title: '셀 편집',
      description:
        '첫 시트의 숫자 하나를 바꾸고, 데이터 아래에 굵은 텍스트, 숫자, 날짜, 불리언, 수식을 추가합니다. 해당 시트와 스타일, 공유 문자열, 워크북 파트만 바뀝니다.',
    },
    '5-rows-columns': {
      title: '행과 열 편집',
      description:
        'B열을 넓히고 C열을 숨기고 D열에 날짜 서식과 날짜를 넣습니다. 데이터 아래에는 높이 40pt인 행과 그룹으로 묶은 행 두 개를 추가합니다.',
    },
  },
};
