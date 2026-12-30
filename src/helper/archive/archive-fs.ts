import { Buffer } from 'buffer';
import { ArchiveError } from '../../errors';
import Archive from './archive';
import * as fs from '../../platform';
import path from 'path';
import { ArchiveParams, AutomizerParams } from '../../types/types';
import IArchive, { ArchivedFile } from '../../interfaces/iarchive';
import { XmlDocument } from '../../types/xml-types';
import ArchiveJszip from './archive-jszip';
import {
  copyDir,
  ensureDirectoryExistence,
  exists,
  FileHelper,
  makeDirIfNotExists,
} from '../file-helper';
import { compressFolder, extractToFolder } from '../jszip-helper';
import { limitsOf, loadZip } from '../../extensions/limits';
import { decodeXml, isXmlText, notXml } from '../../extensions/limits/xml-part';

/**
 * Part of the name of an extracted template. Raise it when the checks on
 * extraction get stricter, so that folders extracted without them are not used.
 */
const EXTRACTION_CHECKS = 2;

export default class ArchiveFs extends Archive implements IArchive {
  archive: boolean;
  params: ArchiveParams;
  dir: string = undefined;
  templatesDir: string;
  templateDir: string;
  outputDir: string;
  workDir: string;
  isActive: boolean;
  isRoot: boolean;
  filename: string;
  private opened: Promise<this>;

  constructor(filename: string, params: ArchiveParams) {
    super(filename, params);
  }

  /**
   * Extracts the template and prepares the work dir on first use.
   * Idempotent; every method touching the extracted files awaits this.
   */
  private ensureOpen(): Promise<this> {
    if (this.archive) {
      return Promise.resolve(this);
    }
    this.opened = this.opened ?? this.initialize();
    return this.opened;
  }

  private async initialize() {
    this.setPaths();

    await this.assertDirs();
    await this.extractFile(this.filename);

    if (!this.params.name) {
      await this.prepareWorkDir(this.filename);
      this.isRoot = true;
    }

    this.archive = true;

    return this;
  }

  setPaths(): void {
    this.dir = this.params.baseDir + '/';
    this.templatesDir = this.dir + 'templates' + '/';
    this.outputDir = this.dir + 'output' + '/';
    this.templateDir = undefined;
    this.workDir = this.outputDir + this.params.workDir + '/';
  }

  async assertDirs(): Promise<void> {
    makeDirIfNotExists(this.dir);
    makeDirIfNotExists(this.templatesDir);
    makeDirIfNotExists(this.outputDir);
    makeDirIfNotExists(this.workDir);
  }

  async extractFile(file: string) {
    const targetDir = this.getTemplateDir(file);

    if (exists(targetDir)) {
      return;
    }

    // extract beside the target and rename, so a parallel instance never
    // sees a half-extracted template
    const tmpDir = targetDir.slice(0, -1) + '.' + fs.randomUUID();
    try {
      await extractToFolder(file, tmpDir, this.params?.limits);
      await ArchiveFs.renameDir(tmpDir, targetDir);
    } catch (error) {
      if (!exists(targetDir)) {
        throw error;
      }
    } finally {
      // also left when a parallel instance was first: renameDir resolves
      await fs.rm(tmpDir, { recursive: true, force: true });
    }
  }

  /**
   * Windows refuses a rename with EPERM/EACCES/EBUSY while another rename to
   * the same target runs or a scanner holds the fresh files; retry briefly.
   * Resolves without renaming once a parallel instance created the target.
   */
  static async renameDir(from: string, to: string): Promise<void> {
    for (let attempt = 0; ; attempt++) {
      try {
        await fs.rename(from, to);
        return;
      } catch (error) {
        if (exists(to)) return;
        const code = (error as NodeJS.ErrnoException).code;
        const transient = ['EPERM', 'EACCES', 'EBUSY'].includes(code);
        if (!transient || attempt >= 10) throw error;
        await new Promise((resolve) => setTimeout(resolve, 20 * (attempt + 1)));
      }
    }
  }

  getTemplateDir(file: string): string {
    const info = FileHelper.getFileInfo(file);
    // the same file name in another folder, or an edited file, is another
    // template. By content: an edit can keep the size and the mtime
    const content = exists(file) ? fs.readFileSync(file) : undefined;
    // Only reuse an extraction validated with the same effective ZIP limits.
    const { entries, xmlPartSize, xmlTotalSize, totalSize } = limitsOf(
      this.params.limits,
    );
    const key = fs
      .sha256(
        [
          EXTRACTION_CHECKS,
          path.resolve(file),
          content && fs.sha256(content),
          entries,
          xmlPartSize,
          xmlTotalSize,
          totalSize,
        ].join('|'),
      )
      .slice(0, 16);
    this.templateDir = this.templatesDir + info.base + '-' + key + '/';
    return this.templateDir;
  }

  async prepareWorkDir(templateDir: string) {
    await this.cleanupWorkDir();

    // hashes the whole file: once is enough
    const fromTemplate = this.templateDir ?? this.getTemplateDir(templateDir);
    await copyDir(fromTemplate, this.workDir);
  }

  fileExists(file: string) {
    // not extracted yet: nothing exists (getPath has no folder to join)
    if (!this.archive) return false;
    return exists(this.getPath(file));
  }

  async folder(dir: string): Promise<ArchivedFile[]> {
    await this.ensureOpen();
    const path = this.getPath(dir);
    const files: ArchivedFile[] = [];

    if (!exists(path)) {
      return files;
    }

    const entries = await fs.readdir(path, { withFileTypes: true });
    for (const entry of entries) {
      if (!entry.isDirectory()) {
        files.push({
          name: dir + '/' + entry.name,
          relativePath: entry.name,
        });
      }
    }

    return files;
  }

  async read(file: string): Promise<string | Buffer> {
    await this.ensureOpen();

    const path = this.getPath(file);
    return await fs.readFile(path);
  }

  getPath(file: string): string {
    return ArchiveFs.inside(
      this.isRoot ? this.workDir : this.templateDir,
      file,
    );
  }

  /**
   * Joins a part path (often taken from a template's rels) onto dir and
   * refuses one that leaves it, e.g. `ppt/media/../../../../etc/passwd`.
   */
  static inside(dir: string, file: string): string {
    const root = path.resolve(dir);
    const target = path.resolve(root, file);
    if (target !== root && !target.startsWith(root + path.sep)) {
      throw new ArchiveError('Part path leaves the archive: ' + file, {
        file,
      });
    }
    return dir + file;
  }

  async write(file: string, data: string | Buffer): Promise<this> {
    await this.ensureOpen();
    const filename = ArchiveFs.inside(this.workDir, file);
    ensureDirectoryExistence(filename);
    await fs.writeFile(filename, data);
    return this;
  }

  async remove(file: string): Promise<void> {
    await this.ensureOpen();
    const path = this.getPath(file);
    if (exists(path)) {
      await fs.unlink(path);
    }
    // a buffered DOM would be serialized back into the archive on output
    this.buffer.delete(file);
  }

  private completed?: Promise<{ file: string; stat: fs.Stats }>;

  async output(location: string, params: AutomizerParams): Promise<void> {
    if (!this.params.cleanupWorkDir) {
      return this.writeOutput(location, params);
    }

    // Finalization runs once. After cleanup the complete archive is on
    // disk only. Reuse that file without retaining a large deck in memory.
    const destination = path.resolve(location);
    if (!this.completed) {
      this.completed = this.writeOutput(destination, params)
        .then(async () => ({
          file: destination,
          stat: await fs.stat(destination),
        }))
        .catch((error) => {
          // A failed compression leaves the work directory available for retry.
          this.completed = undefined;
          throw error;
        });
      await this.completed;
      await this.cleanupWorkDir();
      return;
    }
    const { file, stat } = await this.completed;
    const current = await fs.stat(file);
    if (
      current.dev !== stat.dev ||
      current.ino !== stat.ino ||
      current.size !== stat.size ||
      current.mtimeMs !== stat.mtimeMs
    ) {
      throw new Error(
        'The previous presentation changed after cleanup: ' + file,
      );
    }
    if (file === destination) return;

    // Replace a destination only after a complete copy, without following
    // an existing symlink at the destination.
    const temp = destination + '.' + fs.randomUUID();
    try {
      await fs.copyFile(file, temp);
      await fs.rename(temp, destination);
    } finally {
      await fs.rm(temp, { force: true });
    }
  }

  private async writeOutput(
    location: string,
    params: AutomizerParams,
  ): Promise<void> {
    await this.ensureOpen();
    await this.writeBuffer(this);
    this.setOptions(params);

    if (exists(location)) {
      await fs.rm(location);
    }

    await compressFolder(this.workDir, location, this.options);
  }

  async cleanupWorkDir(): Promise<void> {
    if (!exists(this.workDir)) {
      return;
    }

    await fs.rm(this.workDir, { recursive: true, force: true });
  }

  async readXml(file: string): Promise<XmlDocument> {
    const isBuffered = this.fromBuffer(file);

    if (!isBuffered) {
      const buffer = (await this.read(file)) as Buffer;
      if (!buffer) {
        throw new ArchiveError('No buffer for file: ' + file, { file });
      }

      const xmlString = decodeXml(buffer);
      if (!isXmlText(file, xmlString)) throw notXml(file);
      const XmlDocument = this.parseXml(xmlString);
      this.toBuffer(file, XmlDocument);

      return XmlDocument;
    } else {
      return isBuffered.content;
    }
  }

  writeXml(file: string, XmlDocument: XmlDocument): void {
    this.toBuffer(file, XmlDocument);
  }

  async flushXml(file: string): Promise<void> {
    await this.flushBuffered(this, file);
  }

  /**
   * Used for worksheets only
   **/
  async extract(file: string): Promise<ArchiveJszip> {
    const contents = (await this.read(file)) as Buffer;
    const newArchive = new ArchiveJszip(file, this.params);
    newArchive.archive = await loadZip(contents, this.params?.limits);
    return newArchive;
  }
}
