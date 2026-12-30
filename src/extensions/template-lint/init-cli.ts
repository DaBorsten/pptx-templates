import fs from 'fs';
import path from 'path';
import { CliIO, optionValue, printable, style } from './cli';
import { CONFIG_FILE, expandFiles, readConfig, resolveConfig } from './config';
import { readText } from './json-file';
import { templateDataSkeleton } from './lint';
import { mergeDataSkeleton, TemplateDataSkeleton } from './skeleton';
import { LintTemplateOptions } from './types';

export const INIT_USAGE = `Usage: pptx-templates init <file.pptx>... [-o <data.json>] [options]
       pptx-templates init [--config <file.json>] [options]

Writes example data for PowerPoint templates: every field the {{…}} tags
read, with a placeholder value. Several decks give one combined file.

An existing data file is completed, not replaced: its values stay, only
missing fields are added. Run it again after you add tags.

Options:
  -o, --out <data.json>     Write to this file (default: print the data)
  -c, --config <file.json>  Write the data files a config file names, each
                            from the decks mapped to it; without files,
                            ${CONFIG_FILE} in this folder is used
  --opening-tag <text>      Tag start (default: {{)
  --closing-tag <text>      Tag end (default: }})
  --fix-smart-quotes        Accept typographic quotes, like renderTemplate's
                            fixSmartQuotes option
  --color / --no-color      Force colors on or off
  -h, --help                Show this help

Placeholders: the path as text ("kunde.name"), true for values that are only
tested ({{IF kunde.vip}}), 1 for numbers (preis.toFixed(2), preis * 2), one
entry for lists ({{FOR p IN produkte}}).
Exit code: 0 done, 2 invalid call or unreadable file.`;

type InitArgs = {
  files: string[];
  out?: string;
  configFile?: string;
  options: LintTemplateOptions;
  color?: boolean;
  help: boolean;
};

const parseInitArgs = (args: string[]): InitArgs => {
  const parsed: InitArgs = { files: [], options: {}, help: false };
  let endOfOptions = false;
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (arg === '--' && !endOfOptions) {
      endOfOptions = true;
      continue;
    }
    const value = () => optionValue(arg, args[++i]);
    // after `--` everything is a file name
    switch (endOfOptions ? undefined : arg) {
      case '-h':
      case '--help':
        parsed.help = true;
        break;
      case '-o':
      case '--out':
        parsed.out = value();
        break;
      case '-c':
      case '--config':
        parsed.configFile = value();
        break;
      case '--opening-tag':
        parsed.options.openingTag = value();
        break;
      case '--closing-tag':
        parsed.options.closingTag = value();
        break;
      case '--fix-smart-quotes':
        parsed.options.fixSmartQuotes = true;
        break;
      case '--color':
        parsed.color = true;
        break;
      case '--no-color':
        parsed.color = false;
        break;
      default:
        if (!endOfOptions && arg.startsWith('-')) {
          throw new Error(`Unknown option ${arg}`);
        }
        parsed.files.push(arg);
    }
  }
  if (parsed.configFile && (parsed.files.length || parsed.out)) {
    throw new Error(
      '--config names the files and their data: do not pass files or --out with it',
    );
  }
  return parsed;
};

/** One data file and the decks whose tags fill it. */
type Target = { out?: string; decks: string[]; options: LintTemplateOptions };

/** Marks a number kept as text; no text in a data file starts like this. */
const NUMBER = '\u0000number:';

/**
 * Parses JSON with the numbers JavaScript writes differently (19-digit ids,
 * `1.50`) as marked text, so toJson can write them back as they were.
 */
const parseKeepingNumbers = (text: string): unknown => {
  JSON.parse(text); // the errors of the text itself
  return JSON.parse(
    text.replace(/"(?:[^"\\]|\\.)*"|-?\d[\d.eE+-]*/g, (token) =>
      token[0] === '"' || String(Number(token)) === token
        ? token
        : JSON.stringify(NUMBER + token),
    ),
  );
};

const toJson = (data: unknown) =>
  `${JSON.stringify(data, null, 2).replace(
    /"\\u0000number:([^"]*)"/g,
    '$1',
  )}\n`;

/** Reads an existing data file; undefined if there is none. */
const readExisting = (file: string): Record<string, unknown> | undefined => {
  if (!fs.existsSync(file)) return undefined;
  let value: unknown;
  try {
    value = parseKeepingNumbers(readText(file));
  } catch (error) {
    throw new Error(
      `Cannot read ${file}: ${(error as Error).message}; it was not changed`,
      { cause: error },
    );
  }
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new Error(`${file} is not a JSON object; it was not changed`);
  }
  return value as Record<string, unknown>;
};

/** Replaces `file` in one step, so a failed write leaves the old one. */
export const writeFile = (file: string, text: string | Buffer): void => {
  // a link stays, the file it points to is replaced
  if (fs.existsSync(file)) file = fs.realpathSync(file);
  const temp = `${file}.${process.pid}.tmp`;
  try {
    // wx: never write through a file or symlink someone planted at this name
    fs.writeFileSync(temp, text, { flag: 'wx', mode: 0o600 });
    // keep the replaced file's mode; a new file gets the usual 0644
    fs.chmodSync(
      temp,
      fs.existsSync(file) ? fs.statSync(file).mode & 0o777 : 0o644,
    );
    fs.renameSync(temp, file);
  } catch (error) {
    fs.rmSync(temp, { force: true });
    throw error;
  }
};

/** Writes or completes `out`; returns the line to report. */
const writeData = (
  out: string,
  skeleton: TemplateDataSkeleton,
  decks: number,
  paint: (fn: (t: string) => string, text: string) => string,
): string => {
  const existing = readExisting(out);
  const from = `from ${decks} file(s)`;
  if (!existing) {
    fs.mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
    writeFile(out, toJson(skeleton.data));
    const fields = Object.keys(skeleton.data).length;
    return `${paint(style.bold, 'created')}  ${printable(out)}  ${paint(style.dim, `${fields} top-level field(s) ${from}`)}\n`;
  }
  const { data, added } = mergeDataSkeleton(existing, skeleton.data);
  if (!added.length) {
    return `${paint(style.bold, 'up to date')}  ${printable(out)}  ${paint(style.dim, from)}\n`;
  }
  writeFile(out, toJson(data));
  return (
    `${paint(style.bold, 'completed')}  ${printable(out)}  ${paint(style.dim, `${added.length} field(s) added ${from}`)}\n` +
    added.map((p) => `  + ${paint(style.cyan, printable(p))}\n`).join('')
  );
};

/** Where `file` really is, also if it or its folder does not exist yet. */
const realPathOf = (file: string): string => {
  if (fs.existsSync(file)) return fs.realpathSync(file);
  const parent = path.dirname(file);
  return parent === file
    ? file
    : path.join(realPathOf(parent), path.basename(file));
};

const configTargets = (
  configFile: string,
  cli: LintTemplateOptions,
): { targets: Target[]; notes: string[] } => {
  const config = readConfig(configFile);
  const resolved = resolveConfig(config, configFile);
  if (!resolved.jobs.length) {
    throw new Error(`${configFile}: no file matches its patterns`);
  }
  const options: LintTemplateOptions = {
    ...(config.openingTag !== undefined && { openingTag: config.openingTag }),
    ...(config.closingTag !== undefined && { closingTag: config.closingTag }),
    ...(config.fixSmartQuotes !== undefined && {
      fixSmartQuotes: config.fixSmartQuotes,
    }),
    ...cli,
  };
  const byData = new Map<string, Target>();
  const notes: string[] = [];
  const base = path.resolve(path.dirname(configFile));
  const inside = (file: string, folder: string) =>
    file.startsWith(folder.endsWith(path.sep) ? folder : folder + path.sep);
  for (const job of resolved.jobs) {
    if (!job.dataFile) {
      notes.push(`${job.file} has no "data" in ${configFile}; skipped.`);
      continue;
    }
    const key = path.resolve(job.dataFile);
    // init writes there: never outside the config's folder ("../x.json", or
    // through a link in it)
    if (!inside(key, base) || !inside(realPathOf(key), realPathOf(base))) {
      throw new Error(
        `${configFile}: "data" ${job.dataFile} is outside the config's folder; init does not write there`,
      );
    }
    if (!byData.has(key)) {
      byData.set(key, { out: job.dataFile, decks: [], options });
    }
    byData.get(key).decks.push(job.file);
  }
  return { targets: [...byData.values()], notes };
};

/** `pptx-templates init …`; resolves to the exit code. */
export const runInitCommand = async (
  args: string[],
  io: CliIO,
): Promise<number> => {
  let parsed: InitArgs;
  try {
    parsed = parseInitArgs(args);
  } catch (error) {
    io.stderr(`${(error as Error).message}\n\n${INIT_USAGE}\n`);
    return 2;
  }
  if (parsed.help) {
    io.stdout(`${INIT_USAGE}\n`);
    return 0;
  }
  if (!parsed.files.length && !parsed.configFile) {
    if (fs.existsSync(CONFIG_FILE)) {
      if (parsed.out) {
        io.stderr(
          `--out needs a .pptx file: ${CONFIG_FILE} in this folder names the data files itself.\n\n${INIT_USAGE}\n`,
        );
        return 2;
      }
      parsed.configFile = CONFIG_FILE;
    } else {
      io.stderr(
        `No .pptx file given, and no ${CONFIG_FILE} in this folder.\n\n${INIT_USAGE}\n`,
      );
      return 2;
    }
  }
  const color = parsed.color ?? io.color ?? false;
  const paint = (fn: (t: string) => string, text: string) =>
    color ? fn(text) : text;

  let targets: Target[];
  try {
    if (parsed.configFile) {
      const planned = configTargets(parsed.configFile, parsed.options);
      planned.notes.forEach((note) => io.stderr(`${printable(note)}\n`));
      targets = planned.targets;
    } else {
      targets = [
        {
          out: parsed.out,
          decks: expandFiles(parsed.files).files,
          options: parsed.options,
        },
      ];
    }
  } catch (error) {
    io.stderr(`${printable((error as Error).message)}\n`);
    return 2;
  }

  const functions = new Set<string>();
  let errors = 0;
  for (const target of targets) {
    let skeleton: TemplateDataSkeleton;
    try {
      skeleton = await templateDataSkeleton(target.decks, target.options);
    } catch (error) {
      io.stderr(
        `${printable(`Cannot read ${target.decks.join(', ')}: ${(error as Error).message}`)}\n`,
      );
      return 2;
    }
    skeleton.functions.forEach((name) => functions.add(name));
    errors += skeleton.errorCount;
    if (!target.out) {
      io.stdout(toJson(skeleton.data));
      continue;
    }
    try {
      io.stdout(writeData(target.out, skeleton, target.decks.length, paint));
    } catch (error) {
      io.stderr(`${printable((error as Error).message)}\n`);
      return 2;
    }
  }

  if (functions.size) {
    io.stderr(
      paint(
        style.dim,
        `Called as functions, so not in the data: ${printable([...functions].join(', '))}. Pass them to renderTemplate as additionalJsContext.\n`,
      ),
    );
  }
  if (errors) {
    io.stderr(
      paint(
        style.yellow,
        `${errors} tag error(s) skipped; run pptx-templates lint to see them.\n`,
      ),
    );
  }
  return 0;
};
