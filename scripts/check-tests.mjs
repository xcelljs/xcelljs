// Enforces the test policy (AGENTS.md "Testing"):
// - every source file in packages/*/src has a sibling unit test: foo.ts -> foo.test.ts
// - exempt: test files, src/testing/** (test-only helpers), and index.ts barrels that only re-export
// - coverage exclusions (`v8 ignore`) must say why: `/* v8 ignore next -- reason */`
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('..', import.meta.url));
const problems = [];

/** A file's path in the repository, with `/` on Windows too. */
const nameOf = (file) => relative(root, file).replaceAll(sep, '/');

function walk(dir) {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? walk(path) : [path];
  });
}

function isBarrel(text) {
  const code = text
    .replace(/\/\*[\s\S]*?\*\//g, '')
    .replace(/\/\/.*$/gm, '')
    .replace(/export\s+(type\s+)?(\*|\{[^}]*\})\s+from\s+['"][^'"]+['"];?/g, '')
    .trim();
  return code === '';
}

for (const pkg of readdirSync(join(root, 'packages'))) {
  const src = join(root, 'packages', pkg, 'src');
  let files;
  try {
    files = walk(src).filter((f) => f.endsWith('.ts'));
  } catch {
    continue;
  }
  const set = new Set(files);
  for (const file of files) {
    const rel = nameOf(file);
    const text = readFileSync(file, 'utf8');
    for (const match of text.matchAll(/v8 ignore[^\n*]*/g)) {
      if (!match[0].includes('--'))
        problems.push(`${rel}: "${match[0].trim()}" needs a reason ("-- why")`);
    }
    if (file.endsWith('.test.ts') || rel.includes(`${pkg}/src/testing/`))
      continue;
    if (rel.endsWith('/index.ts') && isBarrel(text)) continue;
    const test = file.replace(/\.ts$/, '.test.ts');
    if (!set.has(test))
      problems.push(`${rel}: missing unit test ${nameOf(test)}`);
  }
}

if (problems.length > 0) {
  console.error(
    `Test policy violations (${problems.length}):\n  ${problems.join('\n  ')}`,
  );
  process.exit(1);
}
console.log('test policy: every source file has a unit test');
