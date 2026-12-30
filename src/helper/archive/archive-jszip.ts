import { Buffer } from 'buffer';
import { log } from '../logger';
import Archive from './archive';
import * as fs from '../../platform';
import JSZip from 'jszip';
import {
  ArchiveParams,
  AutomizerFile,
  AutomizerParams,
} from '../../types/types';
import IArchive, { ArchivedFile } from '../../interfaces/iarchive';
import { XmlDocument } from '../../types/xml-types';
import path from 'path';
import { readFastAsync, rememberWritten } from './jszip-fast-read';
import { loadZip } from '../../extensions/limits';
import { decodeXml, isXmlPart, notXml } from '../../extensions/limits/xml-part';

export default class ArchiveJszip extends Archive implements IArchive {
  archive: JSZip;
  file: Buffer;
  private opened: Promise<this>;

  constructor(filename: AutomizerFile, params: ArchiveParams) {
    super(filename, params);
  }

  /**
   * Opens the underlying zip on first use. Idempotent; every method that
   * needs the loaded archive awaits this. `extract()` creates instances with
   * a preloaded `archive`, so an already present archive short-circuits.
   */
  private ensureOpen(): Promise<this> {
    if (this.archive) {
      return Promise.resolve(this);
    }
    this.opened = this.opened ?? this.initialize();
    return this.opened;
  }

  private async initialize() {
    if (typeof this.filename !== 'object') {
      this.file = await fs.readFile(this.filename);
    } else {
      this.file = this.filename as Buffer;
    }
    this.archive = await loadZip(this.file, this.params?.limits);

    return this;
  }

  fileExists(file: string) {
    if (this.archive === undefined || this.archive.files[file] === undefined) {
      return false;
    }
    return true;
  }

  async folder(dir: string): Promise<ArchivedFile[]> {
    await this.ensureOpen();
    const files = <ArchivedFile[]>[];
    this.archive.folder(dir).forEach((relativePath, file) => {
      if (!relativePath.includes('/')) {
        files.push({
          name: file.name,
          relativePath,
        });
      }
    });
    return files;
  }

  async read(
    file: string,
    type: 'string' | 'nodebuffer',
  ): Promise<string | Buffer> {
    await this.ensureOpen();

    if (!this.archive.files[file]) {
      if (typeof this.filename === 'string') {
        throw new Error(
          'Could not find file ' + file + '@' + path.basename(this.filename),
        );
      } else {
        throw new Error('Could not find file ' + file);
      }
    }

    const object = this.archive.files[file];
    // without JSZip's pipeline where the result is the same
    const fast = await readFastAsync(object, type || 'string');
    if (fast !== undefined) return fast;
    return object.async(type || 'string');
  }

  async write(file: string, data: string | Buffer): Promise<this> {
    await this.ensureOpen();
    this.archive.file(file, data);
    rememberWritten(this.archive.files[file], data);
    return this;
  }

  async remove(file: string): Promise<void> {
    await this.ensureOpen();
    this.archive.remove(file);
    // a buffered DOM would be serialized back into the archive on output
    this.buffer.delete(file);
  }

  async extract(file: string): Promise<ArchiveJszip> {
    const contents = (await this.read(file, 'nodebuffer')) as Buffer;

    const newArchive = new ArchiveJszip(file, this.params);
    newArchive.archive = await loadZip(contents, this.params?.limits);

    return newArchive;
  }

  async output(location: string, params: AutomizerParams): Promise<void> {
    const content = await this.getContent(params);

    await fs.writeFile(location, content).catch((err) => {
      log.error(err);
      throw new Error(`Could not write output file: ${location}`);
    });
  }

  async stream(
    params: AutomizerParams,
    options?: JSZip.JSZipGeneratorOptions<'nodebuffer'>,
  ): Promise<NodeJS.ReadableStream> {
    await this.ensureOpen();
    this.setOptions(params);

    await this.writeBuffer(this);

    const mergedOptions = {
      ...this.options,
      ...options,
    };

    return this.archive.generateNodeStream(mergedOptions);
  }

  async getFinalArchive(): Promise<JSZip> {
    await this.ensureOpen();
    await this.writeBuffer(this);
    return this.archive;
  }

  async getContent(params: AutomizerParams): Promise<Buffer> {
    await this.ensureOpen();
    this.setOptions(params);

    await this.writeBuffer(this);

    return (await this.archive.generateAsync(this.options)) as Buffer;
  }

  async readXml(file: string): Promise<XmlDocument> {
    const isBuffered = this.fromBuffer(file);

    if (!isBuffered) {
      let xmlString: string;
      if (this.params.decodeText) {
        const buffer = (await this.read(file, 'nodebuffer')) as Buffer;
        xmlString = new TextDecoder().decode(buffer);
      } else {
        xmlString = (await this.read(file, 'string')) as string;
      }
      // a UTF-16 byte order mark, read as UTF-8
      if (xmlString.startsWith('\ufffd')) {
        xmlString = decodeXml((await this.read(file, 'nodebuffer')) as Buffer);
      }

      if (!(await isXmlPart(this.archive.files[file]))) throw notXml(file);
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
}
