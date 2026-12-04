import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';

import { resolveTarget } from '../../index.js';

const cwd = process.platform === 'win32' ? 'C:\\work\\ws' : '/work/ws';
const outside = process.platform === 'win32'
  ? 'C:\\Users\\someone\\Documents\\report.docx'
  : '/home/someone/Documents/report.docx';

test('keeps a relative path inside the workspace', () => {
  assert.equal(resolveTarget(cwd, 'docs/report.docx'), path.resolve(cwd, 'docs/report.docx'));
});

test('accepts a backslash relative path', () => {
  const expected = path.resolve(cwd, ...'docs\\report.docx'.split('\\'));
  assert.equal(resolveTarget(cwd, 'docs\\report.docx'), expected);
});

test('refuses a relative escape', () => {
  assert.throws(
    () => resolveTarget(cwd, '..\\secret.docx'),
    error => error.code === 'outside-workspace' && error.status === 403,
  );
});

test('accepts an absolute path outside the workspace', () => {
  assert.equal(resolveTarget(cwd, outside), path.resolve(outside));
});

test('accepts the forward-slash spelling of an outside absolute path', () => {
  assert.equal(resolveTarget(cwd, outside.replace(/\\/g, '/')), path.resolve(outside));
});

test('rejects a non-docx target before touching the filesystem', () => {
  assert.throws(
    () => resolveTarget(cwd, 'notes.txt'),
    error => error.code === 'unsupported-type' && error.status === 415,
  );
});
