// PostToolUse hook: formats a .ts file under src/extensions/ after Claude edits
// it, so `format:check` doesn't fail later. Silent no-op for any other file.
import { spawnSync } from 'node:child_process';
import path from 'node:path';

let input = '';
for await (const chunk of process.stdin) input += chunk;
const file = JSON.parse(input).tool_input?.file_path;
const root = process.env.CLAUDE_PROJECT_DIR ?? process.cwd();
const rel = file && path.relative(root, path.resolve(root, file)).split(path.sep).join('/');
if (rel?.startsWith('src/extensions/') && rel.endsWith('.ts')) {
  spawnSync(
    process.execPath,
    [path.join(root, 'node_modules/prettier/bin/prettier.cjs'), '--config', '.prettierrc', '--write', '--log-level', 'warn', rel],
    { cwd: root, stdio: ['ignore', 'ignore', 'inherit'] },
  );
}
