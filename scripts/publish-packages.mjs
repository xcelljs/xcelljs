#!/usr/bin/env node
/**
 * CI release script for the published packages.
 *
 * Runs inside the "Packages Release" GitHub Actions workflow, which is started
 * by a trigger tag pushed with `pnpm release[:patch|:minor|:major]`. Do not run
 * it locally: it pushes to main and stages npm versions through Trusted
 * Publishing. `--dry-run` is for that: it raises the version and packs, and
 * neither commits, pushes nor stages.
 *
 * Order: bump -> pack -> atomic git push (commit + version tag) -> stage.
 * Pushing after the pack keeps a packing failure from moving main, and staging
 * last guarantees that every released version exists on main.
 *
 * It does not build. Each package's `dist` is produced by the workflow's
 * `build` job, from the same version bump, and arrives here as an artifact, so
 * that dependency and build-tool code never runs in the job holding the release
 * token. This script therefore runs without `node_modules` and must stay that
 * way: node builtins, git, `pnpm pack` and `npm stage publish` only.
 *
 * The trusted publishers are configured stage-only, so this script never puts a
 * version on the registry by itself: it stages every package, and a maintainer
 * approves them with 2FA.
 *
 * Level `none` re-stages the current version without bumping, committing or
 * tagging. It is the recovery path when only the staging step failed, so it
 * requires the current version tag to point at HEAD. Packages whose current
 * version is already on the registry are skipped. Every staged version of the
 * release must be approved or rejected first: npm refuses to stage a version
 * that is already staged, and CI cannot see which ones are.
 *
 * Usage: node scripts/publish-packages.mjs <none|patch|minor|major> [--dry-run]
 */
import { spawnSync } from 'node:child_process';
import console from 'node:console';
import {
  appendFileSync,
  existsSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import process from 'node:process';

import { PACKAGES, VERSIONED, raiseVersion, readVersion } from './version.mjs';

const LEVELS = ['none', 'patch', 'minor', 'major'];
const [level, flag] = process.argv.slice(2);
const dryRun = flag === '--dry-run';
if (!LEVELS.includes(level) || (flag !== undefined && !dryRun)) {
  console.error(
    `Usage: node scripts/publish-packages.mjs <${LEVELS.join('|')}> [--dry-run]`,
  );
  process.exit(1);
}

const fail = (message) => {
  console.error(message);
  process.exit(1);
};

const run = (command, args) => {
  const { status } = spawnSync(command, args, { stdio: 'inherit' });
  if (status !== 0) fail(`${command} ${args.join(' ')} failed.`);
};

const capture = (command, args) => {
  const { status, stdout, stderr } = spawnSync(command, args, {
    encoding: 'utf8',
  });
  if (status !== 0) fail(`${stderr}\n${command} ${args.join(' ')} failed.`);
  return stdout.trim();
};

/** Reported where the maintainer will look for it: the run's summary page. */
const summarize = (lines) => {
  const file = process.env.GITHUB_STEP_SUMMARY;
  if (file) appendFileSync(file, `${lines.join('\n')}\n`);
};

const tagCommit = (tag) => {
  const { status, stdout } = spawnSync(
    'git',
    ['rev-parse', '--verify', '--quiet', `refs/tags/${tag}^{commit}`],
    { encoding: 'utf8' },
  );
  return status === 0 ? stdout.trim() : null;
};

/**
 * A tarball packs happily without its `dist`, and the core's `dist` holds the
 * version it was built at. Checked before anything is pushed.
 */
const requireBuildOutput = (version) => {
  const missing = PACKAGES.flatMap(({ dir, output }) =>
    output.map((file) => `${dir}/dist/${file}`),
  ).filter((file) => !existsSync(file));
  if (missing.length > 0)
    fail(
      `Missing build output: ${missing.join(', ')}. The build job's \`packages-dist\` artifact did not arrive as expected.`,
    );
  const built = /\bVERSION = ["']([^"']+)["']/.exec(
    readFileSync('packages/xcelljs/dist/index.js', 'utf8'),
  )?.[1];
  if (built !== version)
    fail(`The core was built as ${built}, but this release is ${version}.`);
};

const approval = [
  'Approve them with 2FA to publish, `@xcelljs/core` first:',
  '',
  '```',
  'npm stage list',
  'npm stage approve <stage-id>   # once per package',
  '```',
  '',
  'Or approve all of them together under **Staged Packages** in your npm',
  'account settings. Batch actions succeed or fail one by one, and compat and',
  'cli need the new `@xcelljs/core`, so confirm with `npm view` that all of them landed.',
];

const reportStaged = (tag, staged) => {
  if (staged.length === 0) {
    console.log(`Release ${tag}: every version was already published.`);
    summarize([`Release ${tag}: every version was already published.`]);
    return;
  }
  console.log(`Staged ${tag}. Approve to publish: ${staged.join(', ')}`);
  summarize([
    `### Release ${tag} is staged, not published`,
    '',
    ...staged.map((entry) => `- \`${entry}\``),
    '',
    ...approval,
  ]);
};

const reportStagingFailure = (failed, staged) =>
  summarize([
    `### :warning: Staging failed at \`${failed}\``,
    '',
    ...(staged.length === 0
      ? [
          'Nothing was staged before it, so this release can be retried with',
          '`pnpm release` once the cause is fixed.',
        ]
      : [
          'These versions were staged before the failure and are now pending:',
          '',
          ...staged.map((entry) => `- \`${entry}\``),
          '',
          '**Approve or reject every one of them before retrying with',
          '`pnpm release`.** npm refuses to stage a version that is already',
          'staged. Approved packages are skipped on the retry; rejected ones',
          'are staged again.',
          '',
          ...approval,
        ]),
  ]);

const isPublished = (name, version) => {
  // Fails for a package never published, and prints nothing for a version that
  // does not exist.
  const { status, stdout } = spawnSync(
    'npm',
    ['view', `${name}@${version}`, 'version'],
    { encoding: 'utf8' },
  );
  return status === 0 && stdout.trim() === version;
};

/** One directory each, so that the tarball in it is the package's own. */
const packAll = (into) =>
  PACKAGES.map(({ name, dir }, i) => {
    console.log(`Packing ${name} (${i + 1}/${PACKAGES.length})...`);
    const own = join(into, String(i));
    // `pnpm pack` turns the `workspace:` and `catalog:` ranges into versions
    // from the manifests alone. No package may build here.
    run('pnpm', [
      '-C',
      dir,
      'pack',
      '--ignore-scripts',
      '--pack-destination',
      own,
    ]);
    const [tarball] = readdirSync(own).filter((file) => file.endsWith('.tgz'));
    if (!tarball) fail(`Failed to find the tarball of ${name}.`);
    return join(own, tarball);
  });

const commitTagAndPush = (tag) => {
  run('git', ['add', ...VERSIONED]);
  run('git', ['commit', '-m', `chore: release ${tag}`]);
  run('git', ['tag', '-a', tag, '-m', tag]);
  // Together, so that neither lands without the other.
  run('git', [
    'push',
    '--atomic',
    'origin',
    'HEAD:refs/heads/main',
    `refs/tags/${tag}`,
  ]);
};

const stageAll = (version, tarballs) => {
  const staged = [];
  PACKAGES.forEach(({ name }, i) => {
    const entry = `${name}@${version}`;
    if (isPublished(name, version)) {
      console.log(`Skipping ${entry}: already published.`);
      return;
    }
    console.log(`Staging ${entry} (${i + 1}/${PACKAGES.length})...`);
    // Authentication and provenance come from Trusted Publishing (OIDC), and
    // `access` from each package's `publishConfig`.
    const { status } = spawnSync(
      'npm',
      ['stage', 'publish', tarballs[i], '--ignore-scripts'],
      { stdio: 'inherit' },
    );
    if (status !== 0) {
      reportStagingFailure(entry, staged);
      process.exit(status ?? 1);
    }
    staged.push(entry);
  });
  return staged;
};

// After the workflow's artifact download, which could have written over a
// tracked file.
if (capture('git', ['status', '--porcelain']).length > 0)
  fail('Git working tree is not clean.');

const version = level === 'none' ? readVersion() : raiseVersion(level);
const tag = `v${version}`;
const tagged = tagCommit(tag);
if (level === 'none') {
  if (tagged !== capture('git', ['rev-parse', 'HEAD']))
    fail(`Version tag ${tag} is not on HEAD. Release a new version instead.`);
} else if (tagged) fail(`Git tag ${tag} already exists.`);
requireBuildOutput(version);

const into = mkdtempSync(join(tmpdir(), 'xcelljs-pack-'));
try {
  const tarballs = packAll(into);
  if (dryRun) {
    console.log(`Dry run: ${tag} is packed; nothing was pushed or staged.`);
  } else {
    if (level !== 'none') commitTagAndPush(tag);
    reportStaged(tag, stageAll(version, tarballs));
  }
} finally {
  rmSync(into, { recursive: true, force: true });
}
