import { VERSION } from '@xcelljs/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

describe('xcell entry point', () => {
  const argv = process.argv;
  let log: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    vi.resetModules();
    log = vi.spyOn(console, 'log').mockImplementation(() => {});
  });

  afterEach(() => {
    process.argv = argv;
    process.exitCode = undefined;
    log.mockRestore();
  });

  async function main(...args: string[]): Promise<void> {
    process.argv = ['node', 'xcell', ...args];
    await import('./cli');
  }

  it('passes the arguments after the script name to run and sets the exit code', async () => {
    await main('--version');
    expect(process.exitCode).toBe(0);
    expect(log).toHaveBeenCalledExactlyOnceWith(VERSION);
  });

  it('exits with 2 on an unknown command', async () => {
    await main('frobnicate', 'file.xlsx');
    expect(process.exitCode).toBe(2);
    expect(log).toHaveBeenCalledExactlyOnceWith(
      'xcell: command "frobnicate" is not implemented yet.',
    );
  });

  it('prints help with no arguments', async () => {
    await main();
    expect(process.exitCode).toBe(0);
    expect(log.mock.calls[0]![0]).toContain('Usage:');
  });
});
