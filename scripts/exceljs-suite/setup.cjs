/**
 * What ExcelJS's tests are run with instead of their own
 * `spec/config/setup`: they ask `verquire` for the library by name, and get
 * the one under test. What they take from inside ExcelJS besides — cell
 * names worked out, objects compared — is a tool of theirs, and stays
 * ExcelJS's own.
 */
const path = require('node:path');
const chai = require('chai');

const spec = process.cwd();
const lib = (name) => require(path.join(spec, 'lib', name));
const under = process.env.EXCELJS_SUITE_LIBRARY;
const library = under ? require(under) : lib('exceljs.nodejs');
const ExcelJS = library.default ?? library;

globalThis.verquire = (name) =>
  name === 'exceljs' ? ExcelJS : name === 'doc/enums' ? ExcelJS : lib(name);
globalThis.expect = chai.expect;

chai.use(require('chai-xml'));
chai.use(require('chai-datetime'));
chai.use(require('dirty-chai'));
