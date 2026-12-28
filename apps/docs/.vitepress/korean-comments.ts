/**
 * The comments of the examples, for the Korean pages. The code itself is the
 * same in both languages and is what the tests run; a comment missing here
 * fails the build.
 */
export const KOREAN_COMMENTS: Readonly<Record<string, string>> = {
  '"Data (2)", as Excel names it': '"Data (2)". Excel과 같은 이름 규칙',
  'A formula carries the result Excel saved, if it saved one.':
    '수식 셀에는 Excel이 저장한 계산 결과도 있을 수 있다.',
  "An error is its code, such as '#N/A'.":
    "오류 셀은 '#N/A' 같은 코드로 읽힌다.",
  Uint8Array: 'Uint8Array',
  'before the first row': '첫 행을 쓰기 전에 지정한다',
  bytes: '바이트 배열',
  'copies of rows 3 and 4 before row 10': '3~4행을 복사해 10행 앞에 삽입',
  'do not await yet': '여기서 await하지 않는다',
  'empty again': '셀을 비운다',
  'first: new cells take it': '셀을 만들기 전에 지정해야 적용된다',
  'formulas naming it follow': '이 표를 참조하는 수식도 갱신된다',
  'formulas naming the sheet follow': '이 시트를 참조하는 수식도 갱신된다',
  'names from row 1': '열 이름은 1행에서 가져온다',
  'names the cause; the sheet is as it was': '오류 원인. 시트는 바뀌지 않는다',
  'new cells in C': 'C열에 새로 만드는 셀에 적용',
  'no leading "=" needed': '앞에 "="를 붙이지 않는다',
  'number, string or boolean': '숫자, 문자열, 불리언',
  'one column before B': 'B열 앞에 열 하나 삽입',
  "or 'utc'": "또는 'utc'",
  'or a Blob, a File, a stream': 'Blob, File, 스트림도 가능',
  'or a name of your own': '이름을 직접 지정할 수도 있다',
  "or at: 'F2:H8'": "at: 'F2:H8'처럼 범위도 가능",
  'overlaps the first': '첫 번째 병합과 겹친다',
  'row 9 goes': '9행 삭제',
  'still allows sorting; password is optional': '정렬은 허용. 암호는 생략 가능',
  'still bold': '굵게는 유지된다',
  'the header': '머리글',
  'two empty rows before row 5': '5행 앞에 빈 행 두 개 삽입',
};
