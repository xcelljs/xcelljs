// Puts what is not a page beside the built pages, then reads the result back:
// VitePress says nothing about a missing include, a missing `#anchor`, or a
// private address that came along with a document.
import console from 'node:console';
import { cpSync, existsSync, readFileSync, readdirSync } from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';
import process from 'node:process';
import { URL, fileURLToPath } from 'node:url';
import ts from 'typescript';

import { BASE } from './base.mjs';
import { withComments } from './comments.mjs';

const root = fileURLToPath(new URL('../../..', import.meta.url));
const dist = join(root, 'apps/docs/.vitepress/dist');

cpSync(join(root, 'packages/xcelljs/llms.txt'), join(dist, 'llms.txt'));

const files = readdirSync(dist, { recursive: true, withFileTypes: true })
  .filter((entry) => entry.isFile())
  .map((entry) =>
    relative(dist, join(entry.parentPath, entry.name)).replaceAll(sep, '/'),
  );
const problems = [];

// A region that is not there shows its whole file, and an include that is not
// there shows nothing.
const docs = join(root, 'apps/docs');
/** Every path under it, with `/` on Windows too. */
const inDocs = readdirSync(docs, { recursive: true }).map((path) =>
  path.replaceAll(sep, '/'),
);

/** A page's text with its includes in place. */
function whole(page) {
  return readFileSync(join(docs, page), 'utf8').replace(
    /<!--\s*@include:\s*([^\s#]+?)(?:#([\w-]+?))?\s*-->/g,
    (_, path, region) => {
      const file = join(docs, dirname(page), path);
      const text = existsSync(file) ? readFileSync(file, 'utf8') : '';
      if (!region) return text;
      const from = text.indexOf(`<!-- #region ${region} -->`);
      return text.slice(from, text.indexOf(`<!-- #endregion ${region} -->`));
    },
  );
}

/** The TypeScript examples of each page, as a reader sees them. */
const examples = new Map();
for (const page of inDocs) {
  if (
    !page.endsWith('.md') ||
    /^(node_modules|(ko\/)?api|\.vitepress)\b/.test(page)
  )
    continue;
  const text = readFileSync(join(docs, page), 'utf8');
  const shown = [...whole(page).matchAll(/^```ts\n([\s\S]*?)^```$/gm)].map(
    (m) => m[1],
  );
  examples.set(page, shown);
  for (const [, path, region] of text.matchAll(
    /(?:<!--\s*@include:|^<<<)\s*([^\s#{]+?)(?:#([\w-]+?))?(?:\s*-->|\{\w+\}$)/gm,
  )) {
    const file = join(docs, dirname(page), path);
    const lines = existsSync(file)
      ? readFileSync(file, 'utf8')
          .split('\n')
          .map((line) => line.trim())
      : [];
    const has = (mark) =>
      lines.some((l) => l === `// ${mark}` || l === `<!-- ${mark} -->`);
    if (lines.length === 0) problems.push(`${page}: no file ${path}`);
    else if (
      region &&
      !(has(`#region ${region}`) && has(`#endregion ${region}`))
    )
      problems.push(`${page}: no region ${region} in ${path}`);
    else if (path.endsWith('.ts'))
      shown.push(
        lines
          .slice(
            lines.indexOf(`// #region ${region}`) + 1,
            lines.indexOf(`// #endregion ${region}`),
          )
          .join('\n'),
      );
  }
}

// The tests run the examples among names of their own, so an example can use
// one its reader has never seen. Each name it takes from outside itself is
// imported on the page or named in its text.
const sources = new Map();
for (const [page, shown] of examples) {
  const imports = shown.filter((code) => /^import /.test(code));
  shown.forEach((code, i) => {
    const text = imports.includes(code)
      ? code
      : `${imports.map((c) => c.match(/^import .*$/gm).join('\n')).join('\n')}\n${code}`;
    sources.set(`/${page}/${i}.ts`, { page, text: `${text}\nexport {};` });
  });
}
const options = {
  target: ts.ScriptTarget.ES2023,
  module: ts.ModuleKind.ESNext,
  noResolve: true,
  types: [],
};
const host = ts.createCompilerHost(options);
const { getSourceFile } = host;
host.getSourceFile = (name, ...rest) =>
  sources.has(name)
    ? ts.createSourceFile(name, sources.get(name).text, options.target)
    : getSourceFile(name, ...rest);
const program = ts.createProgram([...sources.keys()], options, host);
for (const [name, { page }] of sources) {
  const text = whole(page);
  for (const { code, messageText, start, length } of [
    ...program.getSyntacticDiagnostics(program.getSourceFile(name)),
    ...program.getSemanticDiagnostics(program.getSourceFile(name)),
  ]) {
    // 2304 and its like: "Cannot find name"; 1xxx: not TypeScript at all.
    const said = ts.flattenDiagnosticMessageText(messageText, ' ');
    if (code >= 2000 && !said.startsWith('Cannot find name')) continue;
    const word = sources.get(name).text.slice(start, start + length);
    if (code < 2000 || !text.includes(`\`${word}\``))
      problems.push(`${page}: an example uses ${word}: ${said}`);
  }
}

/** A page's address without the `index.html` or `.html` its file has. */
const addressOf = (path) =>
  path.replace(/\/index\.html$|\.html$/, (end) =>
    end.startsWith('/') ? '/' : '',
  );

/** Each page's address, as links write it, and the ids on it. */
const pages = new Map();
for (const file of files) {
  if (!file.endsWith('.html')) continue;
  const html = readFileSync(join(dist, file), 'utf8');
  const ids = new Set([...html.matchAll(/\sid="([^"]*)"/g)].map((m) => m[1]));
  pages.set(addressOf(`/${file}`), { html, ids });
}

for (const [page, { html, ids }] of pages) {
  // An address without the base is right in no place but the root of a site.
  for (const [, address] of html.matchAll(/\s(?:href|src)="(\/[^"]*)"/g))
    if (!address.startsWith(BASE))
      problems.push(`${page}: ${address} is not under ${BASE}`);
  for (const [, href] of html.matchAll(/<a\b[^>]*\shref="([^"]*)"/g)) {
    if (/^[a-z][a-z\d+.-]*:/i.test(href)) continue;
    const [path, hash] = href.split('#');
    const target = new URL(
      path.startsWith(BASE) ? path.slice(BASE.length - 1) : path,
      `http://site${page}`,
    ).pathname;
    const known =
      path === ''
        ? { ids }
        : (pages.get(target) ?? pages.get(addressOf(target)));
    if (!known && files.includes(target.slice(1))) continue;
    if (!known) problems.push(`${page}: no page at ${href}`);
    else if (hash && !known.ids.has(decodeURIComponent(hash)))
      problems.push(`${page}: no such place as ${href}`);
  }
}

// Korean pages are translations, kept in step by hand. What a translation leaves
// as it is has to be the same in both: the places a page has, its code, the names
// it mentions, and the numbers of its tables.
/** What has to be the same on a page and its translation. */
function fixed(page) {
  const text = whole(page);
  const fences = /^```(\w*).*\n([\s\S]*?)^```$/gm;
  const prose = text.replace(fences, '');
  const address = page.replace(/(^|\/)index\.md$|\.md$/, '$1');
  return {
    places: [...pages.get(`/${address}`).html.matchAll(/<h[2-6] id="([^"]*)"/g)]
      .map((m) => m[1])
      .filter((id) => !id.startsWith('VP')),
    code: [
      ...[...text.matchAll(fences)].map(
        ([, language, code]) =>
          `${language}\n${withComments(code, language === 'bash' ? '#' : '//', () => '')}`,
      ),
      ...[...text.matchAll(/^<<< .*\/(.*)$/gm)].map((m) => m[1]),
    ],
    names: [
      ...new Set(
        [...prose.matchAll(/`([^`]+)`/g)].map((m) => m[1].replace(/\s+/g, ' ')),
      ),
    ].sort(),
    tables: prose
      .split('\n')
      .filter((line) => line.startsWith('|'))
      .map((line) =>
        (line.replace(/`[^`]*`/g, '').match(/\d[\d.,]*/g) ?? []).join(' '),
      ),
  };
}
const written = inDocs.filter(
  (page) =>
    page.endsWith('.md') &&
    !/^(?:node_modules|\.vitepress|(?:ko\/)?api)\b|status\.md$/.test(page),
);
for (const page of written.filter((name) => !name.startsWith('ko/'))) {
  if (!written.includes(`ko/${page}`)) {
    problems.push(`${page}: has no Korean page`);
    continue;
  }
  const [english, korean] = [fixed(page), fixed(`ko/${page}`)];
  for (const what of Object.keys(english)) {
    const [a, b] = [english[what], korean[what]];
    if (JSON.stringify(a) === JSON.stringify(b)) continue;
    const only = (x, y) => JSON.stringify(x.filter((one) => !y.includes(one)));
    problems.push(
      `ko/${page}: ${what} differ; only in English ${only(a, b)}, only in Korean ${only(b, a)}`,
    );
  }
}

// Nothing of the machine that built it.
const PRIVATE = /\/Users\/|\/home\/runner\//;
for (const file of files) {
  if (!/\.(html|js|json|css|txt|map)$/.test(file)) continue;
  const found = PRIVATE.exec(readFileSync(join(dist, file), 'utf8'));
  if (found) problems.push(`${file}: says ${JSON.stringify(found[0])}`);
}

if (problems.length > 0) {
  console.error(`The site has problems:\n  ${problems.join('\n  ')}`);
  process.exit(1);
}
console.log(`site: ${pages.size} pages, every link and anchor found`);
