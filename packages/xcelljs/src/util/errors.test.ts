import { describe, expect, it } from 'vitest';

import {
  OpcError,
  SpreadsheetError,
  WriteError,
  XcellError,
  XmlError,
  ZipError,
} from './errors';

describe('errors', () => {
  it.each([
    ['XcellError', XcellError],
    ['ZipError', ZipError],
    ['OpcError', OpcError],
    ['SpreadsheetError', SpreadsheetError],
    ['WriteError', WriteError],
  ] as const)('%s is an XcellError named after its class', (name, Type) => {
    const error = new Type('boom');
    expect(error).toBeInstanceOf(Error);
    expect(error).toBeInstanceOf(XcellError);
    expect(error).toBeInstanceOf(Type);
    expect(error.name).toBe(name);
    expect(error.message).toBe('boom');
  });

  it('passes the cause through', () => {
    const cause = new Error('root');
    expect(new ZipError('wrapped', { cause }).cause).toBe(cause);
  });

  it('XmlError appends the offset when known', () => {
    const located = new XmlError('unexpected <', 12);
    expect(located).toBeInstanceOf(XcellError);
    expect(located.name).toBe('XmlError');
    expect(located.message).toBe('unexpected < (at offset 12)');
    expect(located.offset).toBe(12);

    const zero = new XmlError('bad', 0);
    expect(zero.message).toBe('bad (at offset 0)');

    const unlocated = new XmlError('unexpected end');
    expect(unlocated.message).toBe('unexpected end');
    expect(unlocated.offset).toBeUndefined();
  });
});
