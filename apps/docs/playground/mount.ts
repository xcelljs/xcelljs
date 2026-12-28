import type { Relationship, ZipInput } from './core';
import type { Words } from './words';
import type { LoadedWorkbook, PartInfo } from './workbook';

import {
  PACKAGE_ROOT,
  isExternal,
  isRelationshipsPart,
  sourceOfRelationshipsPart,
  utf8Decode,
} from './core';
import { download, formatBytes, formatMs, h } from './dom';
import { VARIANTS, loadWorkbook, roundTrip, variantFileName } from './workbook';
import { renderXml } from './xml-preview';

interface Sample {
  name: string;
  producer: string;
  features: string[];
  excelOpenable: boolean;
}

const MAX_PREVIEW_BYTES = 2 * 1024 * 1024;

/** The page before a workbook is opened. */
function skeleton(words: Words): Node[] {
  const tab = (name: keyof Words['tabs']) =>
    h(
      'button',
      {
        role: 'tab',
        'data-tab': name,
        'aria-selected': String(name === 'parts'),
      },
      words.tabs[name],
    );
  return [
    h(
      'section',
      { class: 'loader', 'data-id': 'loader' },
      h(
        'label',
        { class: 'dropzone', 'data-id': 'dropzone' },
        h('input', {
          type: 'file',
          class: 'file-input',
          'data-id': 'file-input',
          accept: '.xlsx,.xlsm,.xltx,.xltm,.zip',
        }),
        h('span', { class: 'dropzone-title' }, words.drop),
        h('span', { class: 'dropzone-hint' }, words.choose),
      ),
      h(
        'div',
        { class: 'samples' },
        h('span', { class: 'samples-label' }, words.samples),
        h('div', { class: 'samples-list', 'data-id': 'samples' }),
      ),
      h('p', { class: 'privacy' }, words.privacy),
    ),
    h('p', { class: 'error', 'data-id': 'error', role: 'alert', hidden: true }),
    h(
      'section',
      { class: 'workspace', 'data-id': 'workspace', hidden: true },
      h('div', { class: 'summary', 'data-id': 'summary' }),
      h(
        'nav',
        { class: 'tabs', role: 'tablist', 'data-id': 'tabs' },
        tab('parts'),
        tab('rels'),
        tab('check'),
        tab('roundtrip'),
      ),
      h(
        'div',
        { class: 'panel', 'data-panel': 'parts' },
        h(
          'div',
          { class: 'split' },
          h(
            'div',
            { class: 'table-wrap' },
            h(
              'table',
              { class: 'parts' },
              h(
                'thead',
                null,
                h(
                  'tr',
                  null,
                  h('th', null, words.part),
                  h('th', null, words.contentType),
                  h('th', { class: 'num' }, words.size),
                  h('th', { class: 'num' }, words.compressed),
                ),
              ),
              h('tbody', { 'data-id': 'parts-body' }),
            ),
          ),
          h(
            'aside',
            { class: 'preview', 'data-id': 'preview' },
            h('p', { class: 'muted' }, words.selectPart),
          ),
        ),
      ),
      h(
        'div',
        { class: 'panel', 'data-panel': 'rels', hidden: true },
        h('div', { 'data-id': 'rels' }),
      ),
      h(
        'div',
        { class: 'panel', 'data-panel': 'check', hidden: true },
        h('div', { 'data-id': 'check' }),
      ),
      h(
        'div',
        { class: 'panel', 'data-panel': 'roundtrip', hidden: true },
        h(
          'div',
          { class: 'roundtrip-intro' },
          h('p', null, words.roundTripIntro),
          h(
            'button',
            { class: 'primary', 'data-id': 'run-roundtrip' },
            words.runRoundTrip,
          ),
        ),
        h('div', { 'data-id': 'roundtrip' }),
      ),
    ),
  ];
}

/**
 * Puts the demo into `root`, with the samples under `samplesUrl`. Returns
 * what to call when the page is left.
 */
export function mount(
  root: HTMLElement,
  words: Words,
  samplesUrl: string,
): () => void {
  let current: LoadedWorkbook | undefined;
  let previewUrl: string | undefined;
  let disposed = false;

  // Looked up inside the root, which keeps its children after it leaves the
  // page: work that ends late still finds what it is after.
  function byId<T extends HTMLElement = HTMLElement>(id: string): T {
    return root.querySelector<T>(`[data-id="${id}"]`)!;
  }

  root.replaceChildren(...skeleton(words));
  setupLoader();
  setupTabs();
  void loadSamples();
  return () => {
    disposed = true;
    if (previewUrl) URL.revokeObjectURL(previewUrl);
  };

  // ---------------------------------------------------------------- loading

  function setupLoader(): void {
    const input = byId<HTMLInputElement>('file-input');
    const zone = byId('dropzone');
    input.addEventListener('change', () => {
      const file = input.files?.[0];
      if (file) void open(file, file.name, file.size);
      input.value = '';
    });
    zone.addEventListener('dragover', (event) => {
      event.preventDefault();
      zone.classList.add('dragging');
    });
    zone.addEventListener('dragleave', () => zone.classList.remove('dragging'));
    zone.addEventListener('drop', (event) => {
      event.preventDefault();
      zone.classList.remove('dragging');
      const file = event.dataTransfer?.files[0];
      if (file) void open(file, file.name, file.size);
    });
  }

  async function loadSamples(): Promise<void> {
    const list = byId('samples');
    try {
      const response = await fetch(`${samplesUrl}index.json`);
      if (!response.ok) throw new Error(String(response.status));
      const samples = (await response.json()) as Sample[];
      for (const sample of samples) {
        list.append(
          h(
            'button',
            {
              class: 'chip',
              title: `${sample.producer}: ${sample.features.join(', ')}`,
              onclick: () => void openSample(sample),
            },
            sample.name,
            !sample.excelOpenable &&
              h('span', { class: 'note' }, words.notForExcel),
          ),
        );
      }
    } catch {
      list.append(h('span', { class: 'muted' }, words.noSamples));
    }
  }

  async function openSample(sample: Sample): Promise<void> {
    const response = await fetch(
      `${samplesUrl}${encodeURIComponent(sample.name)}`,
    );
    if (!response.ok) return showError(words.cannotFetch(sample.name));
    const bytes = new Uint8Array(await response.arrayBuffer());
    await open(bytes, sample.name, bytes.byteLength);
  }

  /** A File is passed through as a Blob, exercising the random-access Blob reader. */
  async function open(
    input: ZipInput,
    name: string,
    size: number,
  ): Promise<void> {
    showError(undefined);
    try {
      current = await loadWorkbook(input, name, size);
    } catch (error) {
      current = undefined;
      byId('workspace').hidden = true;
      return showError(`${name}: ${errorMessage(error)}`);
    }
    byId('loader').classList.add('compact');
    byId('workspace').hidden = false;
    renderSummary(current);
    renderParts(current);
    void renderRelationships(current);
    renderCheck(current);
    byId('roundtrip').replaceChildren();
    selectTab('parts');
  }

  function showError(message: string | undefined): void {
    const box = byId('error');
    box.hidden = message === undefined;
    box.textContent = message ?? '';
  }

  function errorMessage(error: unknown): string {
    return error instanceof Error
      ? `${error.name}: ${error.message}`
      : String(error);
  }

  // ---------------------------------------------------------------- tabs

  function setupTabs(): void {
    for (const button of byId('tabs').querySelectorAll<HTMLButtonElement>(
      'button',
    )) {
      button.addEventListener('click', () => selectTab(button.dataset.tab!));
    }
    byId('run-roundtrip').addEventListener('click', () => void runRoundTrip());
  }

  function selectTab(tab: string): void {
    for (const button of byId('tabs').querySelectorAll<HTMLButtonElement>(
      'button',
    )) {
      button.setAttribute('aria-selected', String(button.dataset.tab === tab));
    }
    for (const panel of root.querySelectorAll<HTMLElement>('[data-panel]')) {
      panel.hidden = panel.dataset.panel !== tab;
    }
  }

  function setTabCount(tab: string, count: number, tone = ''): void {
    const button = byId('tabs').querySelector<HTMLButtonElement>(
      `[data-tab="${tab}"]`,
    )!;
    button.querySelector('.count')?.remove();
    button.append(h('span', { class: `count ${tone}` }, String(count)));
  }

  // ---------------------------------------------------------------- summary

  function renderSummary(workbook: LoadedWorkbook): void {
    const errors = workbook.issues.filter((i) => i.severity === 'error').length;
    const warnings = workbook.issues.length - errors;
    const total = workbook.parts.reduce(
      (sum, p) => sum + p.uncompressedSize,
      0,
    );
    const stat = (label: string, value: string, title = value) =>
      h(
        'div',
        { class: 'stat' },
        h('div', { class: 'stat-label' }, label),
        h('div', { class: 'stat-value', title }, value),
      );
    byId('summary').replaceChildren(
      stat(words.file, workbook.name),
      stat(words.size, `${formatBytes(workbook.size)} → ${formatBytes(total)}`),
      stat(words.tabs.parts, String(workbook.parts.length)),
      stat(words.openedIn, formatMs(workbook.openMs)),
      stat(
        words.tabs.check,
        errors
          ? words.errors(errors)
          : warnings
            ? words.warnings(warnings)
            : words.noIssues,
      ),
    );
  }

  // ---------------------------------------------------------------- parts

  function renderParts(workbook: LoadedWorkbook): void {
    const body = byId('parts-body');
    body.replaceChildren(
      ...workbook.parts.map((part) => {
        const row = h(
          'tr',
          {
            'data-part': part.partName,
            onclick: () => void preview(part.partName),
          },
          h('td', { class: 'mono' }, part.partName),
          h(
            'td',
            { class: 'ctype' },
            part.contentType ?? `(${words.noContentType})`,
          ),
          h('td', { class: 'num' }, formatBytes(part.uncompressedSize)),
          h(
            'td',
            {
              class: 'num',
              title: part.method === 8 ? 'deflate' : words.stored,
            },
            part.method === 8 ? formatBytes(part.compressedSize) : words.stored,
          ),
        );
        return row;
      }),
    );
    setTabCount('parts', workbook.parts.length);
    const first =
      workbook.parts.find(
        (p) => p.partName.toLowerCase() === '/xl/workbook.xml',
      ) ?? workbook.parts[0];
    if (first) void preview(first.partName);
  }

  async function preview(partName: string): Promise<void> {
    const workbook = current;
    if (!workbook) return;
    const part = workbook.parts.find((p) => p.partName === partName);
    if (!part) return;
    for (const row of byId('parts-body').querySelectorAll<HTMLElement>('tr')) {
      row.classList.toggle('selected', row.dataset.part === partName);
    }
    selectTab('parts');

    const panel = byId('preview');
    if (previewUrl) URL.revokeObjectURL(previewUrl);
    previewUrl = undefined;
    const header = [
      h('h3', null, partName),
      h('div', { class: 'meta' }, describePart(part)),
    ];

    let body: Node[];
    try {
      if (part.uncompressedSize > MAX_PREVIEW_BYTES && !isImage(part)) {
        body = [h('p', { class: 'muted' }, words.tooLarge)];
      } else {
        const bytes = await workbook.pkg.read(partName);
        if (disposed) return;
        body = renderPartBody(part, bytes);
      }
    } catch (error) {
      body = [h('p', { class: 'error' }, errorMessage(error))];
    }
    if (current === workbook) panel.replaceChildren(...header, ...body);
  }

  function describePart(part: PartInfo): string {
    const storage =
      part.method === 8
        ? `deflate ${formatBytes(part.compressedSize)} (${Math.round(
            (part.compressedSize / Math.max(1, part.uncompressedSize)) * 100,
          )}%)`
        : words.stored;
    return `${part.contentType ?? words.noContentType} · ${formatBytes(part.uncompressedSize)} · ${storage}`;
  }

  function isImage(part: PartInfo): boolean {
    return part.contentType?.startsWith('image/') ?? false;
  }

  function isXml(part: PartInfo): boolean {
    const type = part.contentType ?? '';
    return (
      type.endsWith('xml') ||
      type.includes('+xml') ||
      type.includes('vmlDrawing') ||
      /\.(xml|rels|vml)$/i.test(part.partName)
    );
  }

  function renderPartBody(part: PartInfo, bytes: Uint8Array): Node[] {
    if (
      isImage(part) &&
      part.contentType !== 'image/x-emf' &&
      part.contentType !== 'image/x-wmf'
    ) {
      previewUrl = URL.createObjectURL(
        new Blob([bytes as BlobPart], { type: part.contentType! }),
      );
      return [h('img', { src: previewUrl, alt: part.partName })];
    }
    if (isXml(part)) {
      let text: string;
      try {
        text = utf8Decode(bytes);
      } catch {
        return hexDump(bytes);
      }
      try {
        const { node, truncated } = renderXml(text);
        return [
          node,
          truncated && h('p', { class: 'truncated' }, words.truncated),
        ].filter((n): n is Node => n instanceof Node);
      } catch (error) {
        return [
          h('p', { class: 'error' }, words.notWellFormed(errorMessage(error))),
          h('pre', null, text.slice(0, 20_000)),
        ];
      }
    }
    return hexDump(bytes);
  }

  function hexDump(bytes: Uint8Array): Node[] {
    const limit = Math.min(bytes.byteLength, 1024);
    const lines: string[] = [];
    for (let offset = 0; offset < limit; offset += 16) {
      const row = bytes.subarray(offset, Math.min(offset + 16, limit));
      const hex = Array.from(row, (b) => b.toString(16).padStart(2, '0')).join(
        ' ',
      );
      const ascii = Array.from(row, (b) =>
        b >= 0x20 && b < 0x7f ? String.fromCharCode(b) : '.',
      ).join('');
      lines.push(
        `${offset.toString(16).padStart(6, '0')}  ${hex.padEnd(47)}  ${ascii}`,
      );
    }
    return [
      h('pre', null, lines.join('\n')),
      bytes.byteLength > limit &&
        h(
          'p',
          { class: 'truncated' },
          words.firstBytes(limit, bytes.byteLength),
        ),
    ].filter((n): n is HTMLParagraphElement | HTMLPreElement => n !== false);
  }

  // ---------------------------------------------------------------- relationships

  async function renderRelationships(workbook: LoadedWorkbook): Promise<void> {
    const container = byId('rels');
    const relsParts = workbook.pkg.partNames.filter(isRelationshipsPart);
    const groups: Node[] = [];
    let count = 0;
    for (const relsPart of relsParts) {
      const source = sourceOfRelationshipsPart(relsPart);
      let relationships: readonly Relationship[];
      try {
        relationships = await workbook.pkg.relationships(source);
      } catch (error) {
        groups.push(
          h(
            'div',
            { class: 'rels-group' },
            h('h3', null, relsPart),
            h('p', { class: 'error' }, errorMessage(error)),
          ),
        );
        continue;
      }
      count += relationships.length;
      groups.push(
        h(
          'div',
          { class: 'rels-group' },
          h(
            'h3',
            null,
            source === PACKAGE_ROOT ? words.wholePackage : source,
            h(
              'span',
              { class: 'muted' },
              `  ${words.relationships(relationships.length)}`,
            ),
          ),
          h(
            'table',
            null,
            h(
              'thead',
              null,
              h(
                'tr',
                null,
                h('th', null, 'ID'),
                h('th', null, words.type),
                h('th', null, words.target),
              ),
            ),
            h(
              'tbody',
              null,
              ...relationships.map((rel) => {
                const target = workbook.pkg.targetOf(source, rel);
                const exists = target !== undefined && workbook.pkg.has(target);
                return h(
                  'tr',
                  null,
                  h('td', { class: 'mono' }, rel.id),
                  h(
                    'td',
                    { class: 'mono', title: rel.type },
                    shortType(rel.type),
                  ),
                  h(
                    'td',
                    null,
                    isExternal(rel)
                      ? h(
                          'span',
                          { class: 'mono' },
                          `${rel.target} (${words.external})`,
                        )
                      : exists
                        ? h(
                            'button',
                            {
                              class: 'link',
                              onclick: () => void preview(target),
                            },
                            target,
                          )
                        : h(
                            'span',
                            { class: 'mono' },
                            `${target ?? rel.target} (${words.missing})`,
                          ),
                  ),
                );
              }),
            ),
          ),
        ),
      );
    }
    if (current !== workbook) return;
    container.replaceChildren(
      ...(groups.length
        ? groups
        : [h('p', { class: 'muted' }, words.noRelationships)]),
    );
    setTabCount('rels', count);
  }

  function shortType(type: string): string {
    return type.slice(type.lastIndexOf('/') + 1);
  }

  // ---------------------------------------------------------------- check

  function renderCheck(workbook: LoadedWorkbook): void {
    const errors = workbook.issues.filter((i) => i.severity === 'error').length;
    setTabCount(
      'check',
      workbook.issues.length,
      errors ? 'bad' : workbook.issues.length ? 'warn' : '',
    );
    byId('check').replaceChildren(
      workbook.issues.length === 0
        ? statusList([
            {
              ok: true,
              label: words.allResolves,
            },
          ])
        : h(
            'ul',
            { class: 'status-list' },
            ...workbook.issues.map((issue) =>
              h(
                'li',
                {
                  class: `status ${issue.severity === 'error' ? 'bad' : 'warn'}`,
                },
                h(
                  'span',
                  { class: 'mark' },
                  issue.severity === 'error' ? '✕' : '!',
                ),
                h('span', null, issue.message),
              ),
            ),
          ),
    );
  }

  function statusList(
    items: { ok: boolean; label: string; detail?: string }[],
  ): HTMLElement {
    return h(
      'ul',
      { class: 'status-list' },
      ...items.map((item) =>
        h(
          'li',
          { class: `status ${item.ok ? 'ok' : 'bad'}` },
          h('span', { class: 'mark' }, item.ok ? '✓' : '✕'),
          h(
            'div',
            null,
            h('div', null, item.label),
            item.detail && h('div', { class: 'detail mono' }, item.detail),
          ),
        ),
      ),
    );
  }

  // ---------------------------------------------------------------- round-trip

  async function runRoundTrip(): Promise<void> {
    const workbook = current;
    if (!workbook) return;
    const button = byId<HTMLButtonElement>('run-roundtrip');
    const container = byId('roundtrip');
    button.disabled = true;
    try {
      const result = await roundTrip(workbook, words);
      if (current !== workbook) return;
      container.replaceChildren(
        statusList(result.assertions),
        h(
          'p',
          { class: 'muted' },
          words.wrote(
            formatBytes(result.output.byteLength),
            formatMs(result.writeMs),
            formatBytes(workbook.size),
          ),
        ),
        h('h2', { class: 'section' }, words.manualCheck),
        h('p', { class: 'muted' }, words.manualCheckIntro),
        h(
          'div',
          { class: 'downloads' },
          ...VARIANTS.map((variant) =>
            h(
              'div',
              { class: 'download-card' },
              h('strong', null, words.variants[variant.suffix].title),
              h('p', null, words.variants[variant.suffix].description),
              h(
                'button',
                {
                  class: 'secondary',
                  onclick: (event: Event) =>
                    void downloadVariant(event, workbook, variant),
                },
                words.download(variantFileName(workbook.name, variant.suffix)),
              ),
            ),
          ),
        ),
      );
    } catch (error) {
      container.replaceChildren(
        h('p', { class: 'error' }, errorMessage(error)),
      );
    } finally {
      button.disabled = false;
    }
  }

  async function downloadVariant(
    event: Event,
    workbook: LoadedWorkbook,
    variant: (typeof VARIANTS)[number],
  ): Promise<void> {
    const button = event.currentTarget as HTMLButtonElement;
    button.disabled = true;
    try {
      download(
        await variant.build(workbook.input),
        variantFileName(workbook.name, variant.suffix),
      );
    } catch (error) {
      showError(errorMessage(error));
    } finally {
      button.disabled = false;
    }
  }
}
