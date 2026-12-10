import fs from 'fs';
import os from 'os';
import path from 'path';
import { writeFile } from '../src/extensions/template-lint/init-cli';

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), 'write-file-'));
});
afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

test('creates and replaces the file', () => {
  const file = path.join(dir, 'data.json');
  writeFile(file, 'one');
  writeFile(file, 'two');
  expect(fs.readFileSync(file, 'utf8')).toBe('two');
  expect(fs.readdirSync(dir)).toEqual(['data.json']);
});

test('does not write through a file planted at the temp name', () => {
  const file = path.join(dir, 'data.json');
  writeFile(file, 'old');
  const planted = `${file}.${process.pid}.tmp`;
  fs.writeFileSync(planted, 'planted');
  expect(() => writeFile(file, 'new')).toThrow(/EEXIST/);
  expect(fs.readFileSync(file, 'utf8')).toBe('old');
});

(process.platform === 'win32' ? test.skip : test)(
  'keeps the mode of the replaced file',
  () => {
    const file = path.join(dir, 'data.json');
    writeFile(file, 'one');
    expect(fs.statSync(file).mode & 0o777).toBe(0o644);
    fs.chmodSync(file, 0o640);
    writeFile(file, 'two');
    expect(fs.statSync(file).mode & 0o777).toBe(0o640);
  },
);
