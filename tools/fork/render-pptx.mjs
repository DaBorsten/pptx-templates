#!/usr/bin/env node
/**
 * `bun run render <deck.pptx> [more.pptx …] [--width 1280]`: renders every
 * slide to PNG through the pinned renderer image (tools/render-pptx), so an
 * agent or reviewer can look at a generated deck without PowerPoint.
 *
 * Output: __tests__/render-output/<deck name>/slide-<n>.png (gitignored).
 * LibreOffice is not PowerPoint: use it to spot layout bugs, not to prove
 * PowerPoint fidelity.
 *
 * Node wrapper for the same reasons as validate-pptx.mjs: no shell, and
 * `--mount` copes with spaces and Windows drive letters.
 */
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const repo = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  '..',
  '..',
);
const image = 'pptx-renderer';
const outRoot = path.join(repo, '__tests__', 'render-output');

const args = process.argv.slice(2);
let width = '1280';
const decks = [];
for (let i = 0; i < args.length; i++) {
  if (args[i] === '--width') width = args[++i];
  else decks.push(path.resolve(args[i]));
}
if (decks.length === 0 || !/^\d+$/.test(width ?? '')) {
  console.error('usage: bun run render <deck.pptx> [more.pptx …] [--width 1280]');
  process.exit(1);
}

const docker = (dockerArgs) => {
  const result = spawnSync('docker', dockerArgs, { stdio: 'inherit' });
  if (result.error) {
    console.error(
      result.error.code === 'ENOENT'
        ? 'render-pptx: docker not found (install Docker and make sure it is on PATH)'
        : `render-pptx: ${result.error.message}`,
    );
    process.exit(1);
  }
  if (result.status !== 0) process.exit(result.status ?? 1);
};

docker(['build', '-q', '-t', image, path.join(repo, 'tools', 'render-pptx')]);

for (const deck of decks) {
  if (!fs.existsSync(deck)) {
    console.error(`render-pptx: ${deck} not found`);
    process.exit(1);
  }
  const outDir = path.join(outRoot, path.basename(deck, '.pptx'));
  fs.rmSync(outDir, { recursive: true, force: true });
  fs.mkdirSync(outDir, { recursive: true });
  docker([
    'run',
    '--rm',
    // write the PNGs as the host user on Linux; Docker Desktop maps it itself
    ...(process.getuid
      ? ['--user', `${process.getuid()}:${process.getgid()}`, '-e', 'HOME=/tmp']
      : []),
    '--mount',
    `type=bind,source=${path.dirname(deck)},target=/in,readonly`,
    '--mount',
    `type=bind,source=${outDir},target=/out`,
    image,
    'pptx-thumbnailer',
    `/in/${path.basename(deck)}`,
    '-o',
    '/out',
    '--width',
    width,
  ]);
  const slides = fs.readdirSync(outDir).filter((f) => f.endsWith('.png'));
  console.log(`${slides.length} slides -> ${path.relative(repo, outDir)}`);
}
