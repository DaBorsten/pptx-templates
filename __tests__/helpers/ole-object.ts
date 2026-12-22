import { Buffer } from 'buffer';
import fs from 'fs';
import JSZip from 'jszip';

/*
 * Embedded and linked objects PowerPoint can open: it refuses a deck whose
 * p:oleObj has no preview picture, or whose workbook is only some text.
 */

const partOf = async (template: string, part: string): Promise<Buffer> =>
  (
    await JSZip.loadAsync(
      fs.readFileSync(`${__dirname}/../pptx-templates/${template}`),
    )
  )
    .file(part)
    .async('nodebuffer');

/** A workbook written by Excel. */
export const excelWorkbook = () =>
  partOf('SlideWithCharts.pptx', 'ppt/embeddings/Microsoft_Excel_Worksheet.xlsx');

export const previewPng = () =>
  partOf('SlideWithImages.pptx', 'ppt/media/image3.png');

/** The frame of an object; `link` is the child for a linked one. */
export const oleFrame = (params: {
  id: number;
  name: string;
  progId: string;
  rId: string;
  previewRId: string;
  x?: number;
  link?: string;
}): string => {
  const { id, name, progId, rId, previewRId, x = 0, link } = params;
  const box = `<a:off x="${x}" y="0"/><a:ext cx="914400" cy="914400"/>`;
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm>${box}</p:xfrm>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">' +
    `<p:oleObj name="${name}" r:id="${rId}" imgW="914400" imgH="914400" progId="${progId}">${link ?? '<p:embed/>'}` +
    '<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip r:embed="${previewRId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm>${box}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` +
    '</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>'
  );
};

const SECTOR = 512;
const END = 0xfffffffe;
const FREE = 0xffffffff;

/**
 * An oleObject<n>.bin with a text file in it (Insert > Object > Create from
 * File, progId "Package"): a compound file with an Ole10Native stream.
 */
export const olePackage = (text: string): Buffer => {
  const uint = (value: number, size: 2 | 4) => {
    const bytes = Buffer.alloc(size);
    bytes.writeUIntLE(value, 0, size);
    return bytes;
  };
  const file = Buffer.from('note.txt\0');
  const native = Buffer.concat([
    uint(2, 2),
    file, // label
    file, // original path
    uint(0, 2),
    uint(3, 2),
    uint(file.length, 4),
    file, // temporary path
    uint(Buffer.byteLength(text), 4),
    Buffer.from(text),
  ]);
  // From 4096 bytes on, a stream is in ordinary sectors, not the mini stream.
  const stream = Buffer.alloc(8 * SECTOR);
  uint(stream.length - 4, 4).copy(stream);
  native.copy(stream, 4);

  // sector 0: FAT, sector 1: directory, sectors 2 to 9: the stream
  const header = Buffer.alloc(SECTOR);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(header);
  header.writeUInt16LE(0x3e, 24); // minor version
  header.writeUInt16LE(3, 26); // major version
  header.writeUInt16LE(0xfffe, 28); // little endian
  header.writeUInt16LE(9, 30); // sectors of 2^9 bytes
  header.writeUInt16LE(6, 32); // mini sectors of 2^6 bytes
  header.writeUInt32LE(1, 44); // number of FAT sectors
  header.writeUInt32LE(1, 48); // first directory sector
  header.writeUInt32LE(4096, 56); // smallest stream in ordinary sectors
  header.writeUInt32LE(END, 60); // no mini FAT
  header.writeUInt32LE(END, 68); // no further FAT list
  header.fill(0xff, 76);
  header.writeUInt32LE(0, 76); // the FAT is sector 0

  const fat = Buffer.alloc(SECTOR, 0xff);
  [0xfffffffd, END, 3, 4, 5, 6, 7, 8, 9, END].forEach((next, sector) =>
    fat.writeUInt32LE(next, sector * 4),
  );

  const directory = Buffer.alloc(SECTOR);
  const entry = (
    index: number,
    name: string,
    type: number,
    child: number,
    start: number,
    size: number,
  ) => {
    const at = index * 128;
    directory.write(name, at, 'utf16le');
    directory.writeUInt16LE(name ? (name.length + 1) * 2 : 0, at + 64);
    directory[at + 66] = type;
    directory[at + 67] = 1; // black node
    directory.writeUInt32LE(FREE, at + 68); // left
    directory.writeUInt32LE(FREE, at + 72); // right
    directory.writeUInt32LE(child, at + 76);
    directory.writeUInt32LE(start, at + 116);
    directory.writeUInt32LE(size, at + 120);
  };
  entry(0, 'Root Entry', 5, 1, END, 0);
  // the class id of "Package"
  Buffer.from('0c00030000000000c000000000000046', 'hex').copy(directory, 80);
  entry(1, '\u0001Ole10Native', 2, FREE, 2, stream.length);
  entry(2, '', 0, FREE, 0, 0);
  entry(3, '', 0, FREE, 0, 0);

  return Buffer.concat([header, fat, directory, stream]);
};
