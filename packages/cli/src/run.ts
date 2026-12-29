import type { Finding, Inspection } from '@xcelljs/core';

import type { Disk } from './disk';

import { RULES, VERSION, Workbook, inspect, validate } from '@xcelljs/core';

import { converting, extensionOf } from './convert';
import { DISK } from './disk';
import { printable } from './printable';

const HELP = `xcell ${VERSION}

Usage:
  xcell validate <file>...  Report what would make Excel refuse or repair the file
  xcell inspect <file>...   Say what each file holds: tabs, ranges, formats, parts
  xcell convert <in> -o <out>  Write a workbook as CSV, or a CSV as a workbook

validate and inspect take a pattern such as *.xlsx on Windows as well,
where the shell does not put the files in its place.

Options for validate:
  --json           Write the findings as one JSON document
  --rules          List what validate looks for, and the measurement behind each
  --fix            Put right what has one right answer, and write the file to -o
  -o <file>        Where --fix writes; one file at a time

Options for inspect:
  --json           Write what was found as one JSON document

Options for convert:
  -o <file>        Where to write; the name says which way it goes
  --sheet <name>   Which tab to write out, or what to call the one read in
  --encoding <e>   utf-8, utf-16le or cp949; for the CSV side, either way
  --delimiter <c>  One character; a .tsv file is tab-separated unless told
  --escape-formulas  Put a ' before text Excel would calculate in the CSV
  --space-before-quote  Read a, "b,c" as two fields, dropping the space

A tab called what an option is goes as --sheet=<name>.

convert writes the values a sheet holds. Number formats, styles and
every other tab are not in a CSV and are not carried over. A formula
goes out as the result the file saved for it; one with no saved result
leaves an empty field, and convert says how many did.

validate is the one meant for a build: it gives 1 when it finds
something. With --fix it gives 0 once the file is written, and 1,
writing nothing, when something in the file would need a guess. A file
with nothing wrong is copied as it is. A signature in a file that is
put right does not survive it. inspect only reports, so a file it reads gives 0 whatever
is in it.

Options:
  -h, --help       Show this help
  -v, --version    Show the version
`;

/**
 * Runs the CLI and gives back the exit code. `validate` is the gate:
 * `0` when there is nothing to say, `1` when the file says something
 * Excel will not read, or, with `--fix`, something that could not be
 * put right. `inspect` only reports, so a file it reads
 * gives `0` whatever is in it. Either way `2` means the command was
 * wrong or a file could not be read.
 */
export async function run(
  args: readonly string[],
  out: (line: string) => void = console.log,
  disk: Disk = DISK,
): Promise<number> {
  const [command] = args;
  if (command === undefined || command === '-h' || command === '--help') {
    out(HELP);
    return 0;
  }
  if (command === '-v' || command === '--version') {
    out(VERSION);
    return 0;
  }
  // From here on a line may hold what a file says, which is not to move
  // the cursor or to pass for a line of its own.
  const say = (line: string): void => out(printable(line));
  if (command === 'validate') return await validating(args.slice(1), say, disk);
  if (command === 'inspect') return await inspecting(args.slice(1), say, disk);
  if (command === 'convert') return await converting(args.slice(1), say, disk);
  // Not 1: that is the code for having found something, and a build
  // reading it that way would take a typo for a verdict.
  say(`xcell: command "${command}" is not implemented yet.`);
  return 2;
}

/** One file's findings, or why it could not be read. */
interface Looked {
  readonly file: string;
  readonly findings: readonly Finding[];
  readonly unread?: string;
}

const VALIDATE_OPTIONS = new Set(['--json', '--rules', '--fix', '-o', '--out']);

async function validating(
  args: readonly string[],
  out: (line: string) => void,
  disk: Disk,
): Promise<number> {
  let json = false;
  let fix = false;
  let to: string | undefined;
  const given: string[] = [];
  for (let at = 0; at < args.length; at++) {
    const arg = args[at]!;
    if (arg === '--json') json = true;
    else if (arg === '--fix') fix = true;
    else if (arg === '-o' || arg === '--out') {
      to = args[at + 1];
      // The next option is not this one's value: see `conversion`.
      if (to === undefined || VALIDATE_OPTIONS.has(to)) {
        out(`xcell validate: ${arg} needs a value`);
        return 2;
      }
      at += 1;
    } else if (arg === '--rules') {
      listRules(out);
      return 0;
    } else if (arg.startsWith('-')) {
      out(`xcell validate: unknown option "${arg}"`);
      return 2;
    } else given.push(arg);
  }
  const files = await everyFile(given, disk);
  if (files.length === 0) {
    out('xcell validate: give it a file to read');
    return 2;
  }
  if (fix) return await fixing(files, to, json, out, disk);
  if (to !== undefined) {
    out('xcell validate: -o says where --fix writes; there is no --fix');
    return 2;
  }

  const looked: Looked[] = [];
  for (const file of files) {
    try {
      looked.push({
        file,
        findings: order(await validate(await disk.read(file))),
      });
    } catch (error) {
      looked.push({
        file,
        findings: [],
        unread: error instanceof Error ? error.message : String(error),
      });
    }
  }

  if (json) sayJson(asJson(looked), out);
  else asLines(looked, out);

  if (looked.some((one) => one.unread !== undefined)) return 2;
  return looked.some((one) => one.findings.length > 0) ? 1 : 0;
}

/** The files to read, with each pattern replaced by what it matches. */
async function everyFile(
  given: readonly string[],
  disk: Disk,
): Promise<readonly string[]> {
  return (await Promise.all(given.map((one) => disk.match(one)))).flat();
}

/** What `--fix` made of a file. */
interface Fixed {
  readonly findings: readonly Finding[];
  /** The findings that would need a guess. */
  readonly stuck: ReadonlySet<Finding>;
  readonly bytes: Uint8Array;
}

/**
 * `validate --fix`: `0` when the file was written with nothing left in
 * it to report, `1` when something could not be put right, and then
 * nothing is written, `2` when the command was wrong or the file could
 * not be read or written.
 */
async function fixing(
  files: readonly string[],
  to: string | undefined,
  json: boolean,
  out: (line: string) => void,
  disk: Disk,
): Promise<number> {
  const [file] = files as readonly [string, ...string[]];
  const wrong =
    files.length > 1
      ? `--fix takes one file at a time, not ${String(files.length)}`
      : to === undefined
        ? 'say where --fix is to write with -o'
        : extensionOf(file) !== extensionOf(to)
          ? `--fix writes the same kind of file it reads, and ${JSON.stringify(to)} is named as another`
          : undefined;
  if (to === undefined || wrong !== undefined) {
    out(`xcell validate: ${wrong}`);
    return 2;
  }

  let made: Fixed;
  try {
    made = await putRight(await disk.read(file));
    if (made.stuck.size === 0) await disk.write(to, made.bytes);
  } catch (error) {
    const unread = error instanceof Error ? error.message : String(error);
    if (json) sayJson(asJson([{ file, findings: [], unread }]), out);
    else out(`xcell validate: ${unread}`);
    return 2;
  }

  const { findings, stuck } = made;
  if (json) sayJson(asJson([{ file, findings }], { stuck, to }), out);
  else {
    for (const found of findings)
      out(asLine(file, found) + (stuck.has(found) ? ' — cannot be fixed' : ''));
    const all = `${String(findings.length)} finding${findings.length === 1 ? '' : 's'}`;
    out(
      stuck.size > 0
        ? `xcell validate: ${String(stuck.size)} of ${all} cannot be fixed; ${to} was not written.`
        : findings.length > 0
          ? `xcell validate: fixed ${all}; wrote ${to}`
          : `xcell validate: nothing to fix; wrote ${to} as it was`,
    );
  }
  return stuck.size > 0 ? 1 : 0;
}

/**
 * The file with everything put right that a save with `check: 'fix'`
 * puts right. What `validate` finds and the save does not say it fixed
 * is stuck, whether the save refused over it or passed it by.
 */
async function putRight(bytes: Uint8Array): Promise<Fixed> {
  const findings = order(await validate(bytes));
  if (findings.length === 0) return { findings, stuck: new Set(), bytes };
  const workbook = await Workbook.read(bytes);
  let told: readonly Finding[] = [];
  let made = bytes;
  try {
    made = await workbook.write({
      check: 'fix',
      onFindings: (found) => {
        told = found;
      },
    });
  } catch (error) {
    // The refusal over what is left is an answer; anything else is not.
    if (told.every((one) => one.fixed)) throw error;
  }
  const done = new Set(told.filter((one) => one.fixed).map(keyOf));
  return {
    findings,
    stuck: new Set(findings.filter((one) => !done.has(keyOf(one)))),
    bytes: made,
  };
}

function keyOf({ rule, part, where, message }: Finding): string {
  return JSON.stringify([rule, part, where, message]);
}

function asLine(file: string, found: Finding): string {
  return `${file}:${found.part} ${found.rule} — ${found.message} (${found.where})`;
}

/**
 * The findings in an order that does not move: by part, then by rule,
 * then by where. A build that reads this output should see the same
 * lines every time it runs over the same file.
 */
function order(findings: readonly Finding[]): Finding[] {
  return [...findings].sort(
    (a, b) =>
      compare(a.part, b.part) ||
      compare(a.rule, b.rule) ||
      compare(a.where, b.where),
  );
}

function compare(a: string, b: string): number {
  return a < b ? -1 : a > b ? 1 : 0;
}

function listRules(out: (line: string) => void): void {
  for (const name of Object.keys(RULES).sort()) {
    const rule = RULES[name as keyof typeof RULES];
    out(name);
    out(`  ${rule.says}`);
    out(`  ${rule.measured}`);
  }
}

function asLines(looked: readonly Looked[], out: (line: string) => void): void {
  let said = 0;
  for (const one of looked) {
    if (one.unread !== undefined) {
      out(`${one.file}: cannot read — ${one.unread}`);
      continue;
    }
    for (const found of one.findings) {
      out(asLine(one.file, found));
      said += 1;
    }
  }
  // A file that could not be read is not a file this looked at, and
  // counting it among them would read as a clean bill of health it
  // never gave.
  const read = looked.filter((one) => one.unread === undefined).length;
  const files = `${String(read)} file${read === 1 ? '' : 's'}`;
  const missed = looked.length - read;
  const also =
    missed === 0
      ? ''
      : ` ${String(missed)} file${missed === 1 ? '' : 's'} could not be read.`;
  out(
    (said === 0
      ? `xcell validate: nothing to report in ${files}.`
      : `xcell validate: ${String(said)} finding${said === 1 ? '' : 's'} in ${files}.`) +
      also,
  );
}

/**
 * One JSON document, with the keys in a fixed order and no clock in it.
 * `--fix` adds whether each finding can be fixed, and the file it wrote.
 */
function asJson(
  looked: readonly Looked[],
  fix?: { readonly stuck: ReadonlySet<Finding>; readonly to: string },
): string {
  return JSON.stringify(
    {
      files: looked.map((one) =>
        one.unread === undefined
          ? {
              file: one.file,
              findings: one.findings.map((found) => ({
                rule: found.rule,
                part: found.part,
                where: found.where,
                message: found.message,
                measured: RULES[found.rule].measured,
                ...(fix && { fixable: !fix.stuck.has(found) }),
              })),
            }
          : { file: one.file, unread: one.unread },
      ),
      ...(fix && { wrote: fix.stuck.size === 0 ? fix.to : null }),
    },
    undefined,
    2,
  );
}

/**
 * A JSON document, a line at a time: the only line ends in one are those
 * between its lines, and what `printable` escapes is spelled as JSON
 * spells it, so it reads back as it was.
 */
function sayJson(document: string, out: (line: string) => void): void {
  for (const line of document.split('\n')) out(line);
}

/** One file's inspection, or why it could not be read. */
interface Seen {
  readonly file: string;
  readonly found?: Inspection;
  readonly unread?: string;
}

/**
 * `inspect` is not a gate. A file it managed to read gives `0` whatever
 * is in it; only a command it cannot carry out gives `2`.
 */
async function inspecting(
  args: readonly string[],
  out: (line: string) => void,
  disk: Disk,
): Promise<number> {
  let json = false;
  const given: string[] = [];
  for (const arg of args) {
    if (arg === '--json') json = true;
    else if (arg.startsWith('-')) {
      out(`xcell inspect: unknown option "${arg}"`);
      return 2;
    } else given.push(arg);
  }
  const files = await everyFile(given, disk);
  if (files.length === 0) {
    out('xcell inspect: give it a file to read');
    return 2;
  }

  const seen: Seen[] = [];
  for (const file of files) {
    try {
      seen.push({ file, found: await inspect(await disk.read(file)) });
    } catch (error) {
      seen.push({
        file,
        unread: error instanceof Error ? error.message : String(error),
      });
    }
  }

  if (json)
    sayJson(
      JSON.stringify(
        {
          files: seen.map((one) =>
            one.found === undefined
              ? { file: one.file, unread: one.unread }
              : {
                  file: one.file,
                  ...one.found,
                  // Every sheet carries the same keys, so what reads
                  // this does not have to ask whether one is there.
                  sheets: one.found.sheets.map((sheet) => ({
                    ...sheet,
                    declared: sheet.declared ?? null,
                    used: sheet.used ?? null,
                  })),
                  // A part naming no type keeps the key all the same.
                  parts: one.found.parts.map((part) => ({
                    ...part,
                    contentType: part.contentType ?? null,
                  })),
                  // The same order the lines come in, and the same one
                  // `validate --json` gives.
                  findings: order([...one.found.findings]),
                },
          ),
        },
        undefined,
        2,
      ),
      out,
    );
  else sayInspection(seen, out);

  return seen.some((one) => one.unread !== undefined) ? 2 : 0;
}

function sayInspection(
  seen: readonly Seen[],
  out: (line: string) => void,
): void {
  for (const one of seen) {
    if (one.found === undefined) {
      out(`${one.file}: cannot read \u2014 ${one.unread!}`);
      continue;
    }
    out(one.file);
    for (const sheet of one.found.sheets) {
      const where =
        sheet.used === undefined ? 'no cells' : `cells ${sheet.used}`;
      const claims =
        sheet.declared === undefined
          ? 'says no range'
          : `says ${sheet.declared}`;
      out(
        `  ${sheet.name} (${sheet.kind}, ${sheet.state}) ${where}, ${claims}, ${many(sheet.rows, 'row')}`,
      );
    }
    out(
      `  ${many(one.found.cellFormats, 'cell format')}, ${many(one.found.parts.length, 'part')}`,
    );
    for (const finding of order([...one.found.findings]))
      out(
        `  ${finding.part} ${finding.rule} \u2014 ${finding.message} (${finding.where})`,
      );
  }
}

/** `1 row`, `2 rows`. */
function many(count: number, word: string): string {
  return `${String(count)} ${word}${count === 1 ? '' : 's'}`;
}
