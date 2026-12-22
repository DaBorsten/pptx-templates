// Runs __tests__/browser-output/bench.html (written by bench-browser.mjs) in
// headless Chrome and prints the result. Chrome is taken from CHROME, else
// from the usual install paths. A headless run is slower than a visible
// window; compare baseline and candidate within one run only.
import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const html = resolve('__tests__/browser-output/bench.html');
if (!existsSync(html)) {
  console.error('Run node tools/fork/bench-browser.mjs first.');
  process.exit(1);
}
const chrome = [
  process.env.CHROME,
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
].find((file) => file && existsSync(file));
if (!chrome) {
  console.error('Chrome not found; set CHROME to its path.');
  process.exit(1);
}

const port = 9300 + Math.floor(Math.random() * 600);
const profile = mkdtempSync(join(tmpdir(), 'bench-chrome-'));
const proc = spawn(chrome, [
  '--headless=new',
  `--remote-debugging-port=${port}`,
  `--user-data-dir=${profile}`,
  '--allow-file-access-from-files',
  pathToFileURL(html).href,
]);
const sleep = (ms) => new Promise((done) => setTimeout(done, ms));

try {
  let page;
  for (let i = 0; i < 50 && !page; i++) {
    await sleep(300);
    try {
      const targets = await (await fetch(`http://127.0.0.1:${port}/json`)).json();
      page = targets.find((target) => target.type === 'page');
    } catch {
      // Chrome not listening yet
    }
  }
  if (!page) throw new Error('Chrome did not open the page');
  const ws = new WebSocket(page.webSocketDebuggerUrl);
  await new Promise((done) => (ws.onopen = done));
  let id = 0;
  const evaluate = (expression) =>
    new Promise((done) => {
      const own = ++id;
      ws.addEventListener('message', function listener(event) {
        const message = JSON.parse(event.data);
        if (message.id !== own) return;
        ws.removeEventListener('message', listener);
        done(message.result?.result?.value);
      });
      ws.send(
        JSON.stringify({
          id: own,
          method: 'Runtime.evaluate',
          params: { expression, returnByValue: true },
        }),
      );
    });
  // the page writes its lines into <pre>, ending with Done or a stack
  let text = '';
  for (let i = 0; i < 1200 && !/^Done$|Error/m.test(text); i++) {
    await sleep(1000);
    text = (await evaluate("document.querySelector('pre')?.textContent")) ?? '';
  }
  // a stray \r could overwrite printed output
  for (const line of text.split('\n')) {
    console.log(line.replace(/\n|\r/g, ''));
  }
  ws.close();
  if (!/^Done$/m.test(text)) process.exitCode = 1;
} finally {
  proc.kill();
  await sleep(500);
  rmSync(profile, { recursive: true, force: true, maxRetries: 5 });
}
