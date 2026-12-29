# CLI

<!--@include: ../status.md-->

`@xcelljs/cli`는 `xcell` 명령을 제공합니다. 따로 설치하지 않고 다음과 같이 실행할 수 있습니다.

```bash
npx -p @xcelljs/cli xcell --help
```

`npx xcell`로 줄여 쓰지 마세요. `@xcelljs/cli`가 설치되어 있지 않으면 이름만 같은 다른 패키지가 설치됩니다.
아래 예제처럼 짧게 쓰려면 `npm install --save-dev @xcelljs/cli`로 먼저 설치하세요.

## validate

```bash
xcell validate report.xlsx
xcell validate --fix broken.xlsx -o fixed.xlsx
```

Excel에서 열리지 않거나 복구 메시지가 뜰 만한 문제를 찾습니다. `--fix`는 해결 방법이 명확한 문제를 고쳐
`-o`로 지정한 파일에 저장합니다. 전체 검사 항목은 `--rules`로 확인할 수 있습니다.

`validate`와 `inspect`에는 파일을 여러 개 지정하거나 `*.xlsx` 같은 패턴을 쓸 수 있습니다. Windows의 셸은 패턴을
파일 이름으로 바꿔 주지 않으므로 `xcell`이 직접 찾습니다. 이때 패턴은 경로의 마지막 부분에만 쓸 수 있습니다.

종료 코드를 활용하면 CI에서 문제가 있는 파일을 걸러낼 수 있습니다. **`--fix`를 사용할 때는 발견한 문제가
아니라 해결하지 못한 문제가 기준입니다.** 같은 파일이라도 `--fix` 없이 검사하면 1, `--fix`로 모두 해결하면
0을 반환합니다.

| 종료 코드 | `validate`                      | `validate --fix`                              |
| --------- | ------------------------------- | --------------------------------------------- |
| 0         | 문제 없음                       | 파일 저장 완료. 모두 해결했거나 문제가 없었음 |
| 1         | 문제 발견                       | 해결하지 못한 문제가 있어 저장하지 않음       |
| 2         | 잘못된 명령 또는 파일 읽기 실패 | 왼쪽과 같거나 파일 저장 실패                  |

## inspect

```bash
xcell inspect --json report.xlsx
```

파일의 시트, 사용 범위, 셀 서식, 내부 파트를 보여 줍니다. 정보만 출력하는 명령이므로 파일을 읽을 수만
있으면 내용과 관계없이 종료 코드는 0입니다.

## convert

```bash
xcell convert book.xlsx -o book.csv --sheet Data --escape-formulas
xcell convert data.csv -o data.xlsx --encoding cp949
xcell convert spaced.csv -o spaced.xlsx --space-before-quote
```

변환할 형식은 `-o`에 지정한 파일의 확장자로 결정됩니다. CSV로 변환하면 시트 하나의 값만 저장됩니다. 숫자
서식과 스타일, 다른 시트는 포함되지 않으며, 수식은 파일에 저장되어 있던 계산 결과로 출력됩니다.
따옴표가 제대로 닫히지 않은 CSV는 변환하지 않습니다. 따옴표가 열린 행 번호를 알려 주고, 파일을 만들지 않은 채
종료 코드 2로 끝납니다. `--space-before-quote`를 지정하면 `a, "b,c"`를 `a`와 `b,c` 두 필드로 읽습니다. 지정하지
않으면 세 필드로 나뉩니다([자세히](csv.md#a-whole-file)).
