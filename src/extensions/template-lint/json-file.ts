import fs from 'fs';

/** A text file without the byte order mark some Windows tools put first. */
export const readText = (file: string): string =>
  fs.readFileSync(file, 'utf8').replace(/^\uFEFF/, '');

/** The value of a JSON file. */
export const readJsonFile = (file: string): unknown =>
  JSON.parse(readText(file));
