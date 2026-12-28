import type { DefaultTheme } from 'vitepress';

import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vitepress';

import { FIXTURES, sampleFiles } from '../playground/samples';
import { BASE } from '../scripts/base.mjs';
import { withComments } from '../scripts/comments.mjs';
import { KOREAN_COMMENTS } from './korean-comments';

const at = (path: string): string =>
  fileURLToPath(new URL(path, import.meta.url));

/**
 * Where a link in a document of the repository goes on the site. The
 * documents are shown here as they stand, so their links are to files.
 */
const PAGES: Readonly<Record<string, string>> = {
  'README.md': '/guide/getting-started',
  'SECURITY.md': '/security',
  'benchmarks.md': '/benchmarks',
  'migration.md': '/migration',
  'llms.txt': '/llms.txt',
};

/** Files of the repository the site does not show: their text stays, unlinked. */
const UNLINKED = new Set(['bench']);

/** Served beside the pages, so the browser has to load them itself. */
const OUTSIDE = new Set(['/llms.txt']);

/** The words of the menus, in one language. */
interface Words {
  /** Where the language's pages are: `''` or `/ko`. */
  readonly base: string;
  readonly nav: readonly [guide: string, exceljs: string, demo: string];
  readonly guide: string;
  /** The guide's pages, by file. */
  readonly pages: Readonly<Record<string, string>>;
  readonly more: string;
  readonly others: Readonly<Record<string, string>>;
  readonly all: string;
  readonly groups: Readonly<Record<string, string>>;
}

const ENGLISH: Words = {
  base: '',
  nav: ['Guide', 'From ExcelJS', 'Demo'],
  guide: 'Guide',
  pages: {
    'getting-started': 'Getting started',
    'cells-and-styles': 'Cells and styles',
    sheets: 'Tables, rules, pictures',
    'rows-and-columns': 'Rows, columns and sheets',
    streaming: 'Large files',
    csv: 'CSV',
    checking: 'Checking files',
    cli: 'Command line',
    'coding-agents': 'Coding agents',
  },
  more: 'More',
  others: {
    migration: 'Moving from ExcelJS',
    security: 'Security',
    benchmarks: 'Benchmarks',
  },
  all: 'All of it',
  groups: {
    classes: 'Classes',
    functions: 'Functions',
    interfaces: 'Interfaces',
    'type-aliases': 'Types',
    variables: 'Constants',
  },
};

const KOREAN: Words = {
  base: '/ko',
  nav: ['가이드', 'ExcelJS 마이그레이션', '데모'],
  guide: '가이드',
  pages: {
    'getting-started': '시작하기',
    'cells-and-styles': '셀과 스타일',
    sheets: '표, 규칙, 이미지',
    'rows-and-columns': '행, 열, 시트',
    streaming: '대용량 파일',
    csv: 'CSV',
    checking: '파일 검사',
    cli: 'CLI',
    'coding-agents': '코딩 에이전트',
  },
  more: '더 보기',
  others: {
    migration: 'ExcelJS 마이그레이션',
    security: '보안',
    benchmarks: '벤치마크',
  },
  all: '전체 목록',
  groups: {
    classes: '클래스',
    functions: '함수',
    interfaces: '인터페이스',
    'type-aliases': '타입',
    variables: '상수',
  },
};

/** The menus. The reference's pages are the ones `typedoc` has just written. */
function menus(words: Words): DefaultTheme.Config {
  const { base, nav } = words;
  const items = (pages: Readonly<Record<string, string>>, dir: string) =>
    Object.entries(pages).map(([file, text]) => ({
      text,
      link: `${base}${dir}/${file}`,
    }));
  return {
    nav: [
      {
        text: nav[0],
        link: `${base}/guide/getting-started`,
        activeMatch: `^${base}/guide/`,
      },
      { text: 'API', link: `${base}/api/`, activeMatch: `^${base}/api/` },
      { text: nav[1], link: `${base}/migration` },
      { text: nav[2], link: `${base}/demo` },
    ],
    sidebar: {
      [`${base}/api/`]: [
        { text: words.all, link: `${base}/api/` },
        ...Object.entries(words.groups).map(([dir, text]) => ({
          text,
          collapsed: dir !== 'classes',
          items: readdirSync(at(`../api/${dir}`))
            .filter((file) => file.endsWith('.md'))
            .map((file) => file.slice(0, -3))
            .sort()
            .map((name) => ({
              text: name,
              link: `${base}/api/${dir}/${name}`,
            })),
        })),
      ],
      [`${base}/`]: [
        { text: words.guide, items: items(words.pages, '/guide') },
        { text: words.more, items: items(words.others, '') },
      ],
    },
  };
}

/** An example with its comments in Korean. */
function inKorean(code: string): string {
  return withComments(code, '//', (comment, space) => {
    const said = KOREAN_COMMENTS[comment];
    if (said === undefined)
      throw new Error(`no Korean for the comment ${JSON.stringify(comment)}`);
    return `${space}// ${said}`;
  });
}

if (!existsSync(at('../api/index.md')))
  throw new Error('no API reference: run `pnpm api` first');

export default defineConfig({
  title: 'xcelljs',
  base: BASE,
  sitemap: { hostname: `https://xcelljs.github.io${BASE}` },
  srcExclude: ['status.md', 'ko/status.md'],
  head: [
    ['link', { rel: 'icon', type: 'image/svg+xml', href: `${BASE}logo.svg` }],
    ['link', { rel: 'apple-touch-icon', href: `${BASE}apple-touch-icon.png` }],
    // Korean breaks lines between words, not inside them.
    [
      'style',
      {},
      ':lang(ko) { word-break: keep-all; overflow-wrap: break-word; }',
    ],
  ],
  locales: {
    root: {
      label: 'English',
      lang: 'en',
      description:
        'Read, edit, write and stream Excel workbooks in TypeScript, without breaking them. With an ExcelJS-compatible API for moving existing code.',
      themeConfig: {
        ...menus(ENGLISH),
        footer: { message: 'Released under the MIT License.' },
      },
    },
    ko: {
      label: '한국어',
      lang: 'ko',
      description:
        'Excel 파일을 읽고, 편집하고, 저장하는 TypeScript 라이브러리. 바꾼 곳만 바뀌고 차트와 매크로는 그대로 남습니다. ExcelJS 코드도 쉽게 옮길 수 있습니다.',
      themeConfig: {
        ...menus(KOREAN),
        footer: { message: 'MIT 라이선스로 배포됩니다.' },
        outline: { level: [2, 3], label: '이 페이지의 내용' },
        docFooter: { prev: '이전 페이지', next: '다음 페이지' },
        darkModeSwitchLabel: '화면 테마',
        lightModeSwitchTitle: '라이트 모드로 전환',
        darkModeSwitchTitle: '다크 모드로 전환',
        sidebarMenuLabel: '메뉴',
        returnToTopLabel: '맨 위로',
        langMenuLabel: '언어 변경',
        skipToContentLabel: '본문으로 건너뛰기',
        notFound: {
          title: '페이지를 찾을 수 없습니다',
          quote: '주소가 변경되었거나 삭제된 페이지입니다.',
          linkLabel: '홈으로 이동',
          linkText: '홈으로 이동',
        },
      },
    },
  },
  cleanUrls: true,
  markdown: {
    // Before the plugins, so that the one filling in the examples runs first.
    preConfig(md) {
      const fence = md.renderer.rules.fence!;
      md.renderer.rules.fence = (tokens, i, options, env, self) => {
        const token = tokens[i]! as (typeof tokens)[number] & { src?: unknown };
        if (token.src && String(env.relativePath).startsWith('ko/'))
          token.content = inKorean(token.content);
        return fence(tokens, i, options, env, self);
      };
    },
    config(md) {
      md.core.ruler.push('repository-links', (state) => {
        for (const { children } of state.tokens) {
          let dropped = false;
          for (const token of children ?? []) {
            if (token.type === 'link_close' && dropped) {
              token.hidden = true;
              token.type = 'text';
              dropped = false;
            }
            if (token.type !== 'link_open') continue;
            const href = token.attrGet('href')!;
            const [path, hash] = href.split('#') as [string, string?];
            const file = path.split('/').pop()!;
            if (UNLINKED.has(file)) {
              token.type = 'text';
              dropped = true;
            } else if (file in PAGES && !path.startsWith('/')) {
              const page = PAGES[file]!;
              const base =
                !OUTSIDE.has(page) &&
                String(state.env.relativePath).startsWith('ko/')
                  ? '/ko'
                  : '';
              token.attrSet('href', base + page + (hash ? `#${hash}` : ''));
            }
            const target = token.attrGet('href')!;
            if (OUTSIDE.has(target)) {
              // VitePress puts the base before the pages it knows only.
              token.attrSet('href', BASE + target.slice(1));
              token.attrSet('target', '_self');
            }
          }
        }
      });
    },
  },
  vite: {
    plugins: [
      {
        // Vite answers the base without its last slash with an error page;
        // GitHub Pages sends the reader on, and so does this.
        name: 'xcelljs-base',
        configureServer(server) {
          server.middlewares.use((req, res, next) => {
            const [path, query] = (req.url ?? '').split('?');
            if (path !== BASE.slice(0, -1)) return next();
            res.statusCode = 302;
            res.setHeader('Location', BASE + (query ? `?${query}` : ''));
            res.end();
          });
        },
      },
      {
        name: 'xcelljs-llms',
        configureServer(server) {
          server.middlewares.use(`${BASE}llms.txt`, (_req, res) => {
            res.setHeader('Content-Type', 'text/plain; charset=utf-8');
            res.end(readFileSync(at('../../../packages/xcelljs/llms.txt')));
          });
        },
      },
      {
        // The demo's samples, from disk in dev and among the pages on build.
        name: 'xcelljs-samples',
        apply: (_config, { isSsrBuild }) => !isSsrBuild,
        configureServer(server) {
          server.watcher.add(FIXTURES);
          server.middlewares.use(`${BASE}samples/`, (req, res, next) => {
            const path = decodeURIComponent((req.url ?? '').split('?')[0]!);
            const file = sampleFiles().get(`samples${path}`);
            if (file === undefined) return next();
            res.setHeader(
              'Content-Type',
              path.endsWith('.json')
                ? 'application/json'
                : 'application/octet-stream',
            );
            res.end(file);
          });
        },
        generateBundle() {
          for (const [fileName, source] of sampleFiles())
            this.emitFile({ type: 'asset', fileName, source });
        },
      },
    ],
  },
  themeConfig: {
    logo: '/logo.svg',
    socialLinks: [
      {
        icon: 'github',
        link: 'https://github.com/xcelljs/xcelljs',
        ariaLabel: 'GitHub',
      },
      {
        icon: 'npm',
        link: 'https://www.npmjs.com/package/@xcelljs/core',
        ariaLabel: 'npm',
      },
    ],
    search: {
      provider: 'local',
      options: {
        locales: {
          ko: {
            translations: {
              button: { buttonText: '검색', buttonAriaLabel: '검색' },
              modal: {
                displayDetails: '상세 결과 보기',
                resetButtonTitle: '검색어 지우기',
                backButtonTitle: '검색 닫기',
                noResultsText: '검색 결과가 없습니다:',
                footer: {
                  selectText: '선택',
                  navigateText: '이동',
                  closeText: '닫기',
                },
              },
            },
          },
        },
      },
    },
    outline: [2, 3],
  },
});
