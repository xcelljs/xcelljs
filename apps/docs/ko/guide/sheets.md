# 표, 규칙, 이미지, 인쇄

예제의 `ws`는 워크북의 시트입니다. 여기서 소개하는 기능은 모두
[`Worksheet`](../api/classes/Worksheet.md)에 있으며, 전체 목록은 API 문서를 참고하세요.

## 표 {#tables}

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#tables{ts}

새 열의 이름은 머리글 셀의 값을 따르고, 셀이 비어 있으면 `Column1` 같은 이름이 붙습니다. 표의 크기는
조절할 수 있지만 왼쪽 위 셀의 위치는 바꿀 수 없습니다.

## 데이터 유효성 검사와 조건부 서식 {#validation-and-conditional-formats}

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#rules{ts}

색조, 데이터 막대, 아이콘 집합 등도 지원합니다. 자세한 내용은
[`ConditionalFormat`](../api/type-aliases/ConditionalFormat.md)과
[`DataValidation`](../api/interfaces/DataValidation.md)을 참고하세요.

## 메모, 링크, 이미지, 셀 병합 {#notes-links-pictures-and-merges}

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#extras{ts}

여기서 말하는 메모(note)는 예전 Excel에서 주석(comment)이라고 부르던 기능입니다. `logo`는 이미지 파일의
바이트 배열입니다.

## 인쇄와 시트 보호 {#printing-and-protection}

<<< ../../../../packages/xcelljs/src/guide.integration.test.ts#print{ts}

시트 보호는 실수로 내용을 바꾸는 일을 막는 기능입니다. 암호화가 아니며 쉽게 해제할 수 있으므로 보안
용도로 사용하지 마세요.
