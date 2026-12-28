// The API reference is English in both languages. The Korean site gets its own
// copy, so that its menus, search and language switch work there too.
import { cpSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { URL, fileURLToPath } from 'node:url';

const at = (path) => fileURLToPath(new URL(`../${path}`, import.meta.url));

rmSync(at('ko/api'), { recursive: true, force: true });
cpSync(at('api'), at('ko/api'), { recursive: true });
const index = at('ko/api/index.md');
writeFileSync(
  index,
  readFileSync(index, 'utf8').replace(
    /^# .*\n/,
    '$&\nAPI 문서는 코드 주석에서 자동으로 생성하며 영어로만 제공합니다.\n',
  ),
);
