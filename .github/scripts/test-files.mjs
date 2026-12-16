#!/usr/bin/env node
/*
 * test-files - the test documents of test/ as ZIP files, and into the test
 * classes that read them.
 *
 * The documents the unit tests read are written by hand: each one is a
 * folder test/files/<name>/ that holds its parts as XML. This script zips
 * every folder into test/<name>.docx - [Content_Types].xml first, the other
 * parts in the order of their names, deflated, with a fixed time stamp, so
 * that the same folder gives the same file. The documents saved by Word
 * (test/word/*.docx, see test/README.md) are taken as they are.
 *
 * An ABAP unit test cannot read a file of the repository - on an SAP system
 * abapGit installs src/ only. So the script writes every document, base64
 * encoded, into each test class that holds the lines `" BEGIN GENERATED`
 * and `" END GENERATED` (inside a method with the parameter `name` and the
 * string `result`): `files=docx` behind BEGIN GENERATED takes the documents
 * of test/, `files=word` those of test/word/. The name `*` returns the names
 * of the documents, separated by a blank.
 *
 *   node .github/scripts/test-files.mjs           write the files and the blocks
 *   node .github/scripts/test-files.mjs --check   exit 1 when a ZIP does not hold
 *                                                 its folder or a block differs
 *
 * npm test runs the check; change a file under test/files/, then run
 * `npm run test-files`.
 */
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..');
const TEST = path.join(ROOT, 'test');
const FILES = path.join(TEST, 'files');
const WORD = path.join(TEST, 'word');
const check = process.argv.includes('--check');
let failed = false;

// ---- ZIP ------------------------------------------------------------------

const CRC_TABLE = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
function crc32(buf) {
  let c = 0xffffffff;
  for (const b of buf) c = CRC_TABLE[(c ^ b) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

// 1980-01-01 00:00, the first time a ZIP can hold
const DOS_TIME = 0;
const DOS_DATE = (0 << 9) | (1 << 5) | 1;

function zip(entries) {
  const local = [];
  const central = [];
  let offset = 0;
  for (const { name, data } of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const deflated = zlib.deflateRawSync(data, { level: 9 });
    const crc = crc32(data);
    const head = Buffer.alloc(30);
    head.writeUInt32LE(0x04034b50, 0);
    head.writeUInt16LE(20, 4);
    head.writeUInt16LE(0x0800, 6); // the name is UTF-8
    head.writeUInt16LE(8, 8); // deflated
    head.writeUInt16LE(DOS_TIME, 10);
    head.writeUInt16LE(DOS_DATE, 12);
    head.writeUInt32LE(crc, 14);
    head.writeUInt32LE(deflated.length, 18);
    head.writeUInt32LE(data.length, 22);
    head.writeUInt16LE(nameBuf.length, 26);
    head.writeUInt16LE(0, 28);
    local.push(head, nameBuf, deflated);
    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50, 0);
    dir.writeUInt16LE(20, 4);
    dir.writeUInt16LE(20, 6);
    dir.writeUInt16LE(0x0800, 8);
    dir.writeUInt16LE(8, 10);
    dir.writeUInt16LE(DOS_TIME, 12);
    dir.writeUInt16LE(DOS_DATE, 14);
    dir.writeUInt32LE(crc, 16);
    dir.writeUInt32LE(deflated.length, 20);
    dir.writeUInt32LE(data.length, 24);
    dir.writeUInt16LE(nameBuf.length, 28);
    dir.writeUInt32LE(offset, 42);
    central.push(dir, nameBuf);
    offset += head.length + nameBuf.length + deflated.length;
  }
  const size = central.reduce((n, b) => n + b.length, 0);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(size, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, ...central, end]);
}

// the entries of a ZIP: name and inflated bytes, read from its central directory
function unzip(buf) {
  const end = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  const count = buf.readUInt16LE(end + 10);
  let p = buf.readUInt32LE(end + 16);
  const out = [];
  for (let i = 0; i < count; i++) {
    const method = buf.readUInt16LE(p + 10);
    const csize = buf.readUInt32LE(p + 20);
    const nlen = buf.readUInt16LE(p + 28);
    const elen = buf.readUInt16LE(p + 30);
    const clen = buf.readUInt16LE(p + 32);
    const at = buf.readUInt32LE(p + 42);
    const name = buf.toString('utf8', p + 46, p + 46 + nlen);
    const start = at + 30 + buf.readUInt16LE(at + 26) + buf.readUInt16LE(at + 28);
    const raw = buf.subarray(start, start + csize);
    out.push({ name, data: method === 8 ? zlib.inflateRawSync(raw) : Buffer.from(raw) });
    p += 46 + nlen + elen + clen;
  }
  return out;
}

// ---- the folders ------------------------------------------------------------

function walk(dir, prefix = '') {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory()
    ? walk(path.join(dir, e.name), `${prefix}${e.name}/`)
    : [`${prefix}${e.name}`]));
}

function entries(folder) {
  const names = walk(folder).sort((a, b) => {
    if (a === '[Content_Types].xml') return -1;
    if (b === '[Content_Types].xml') return 1;
    return a < b ? -1 : a > b ? 1 : 0;
  });
  return names.map((name) => ({ name, data: fs.readFileSync(path.join(folder, name)) }));
}

const docx = {};
for (const name of fs.existsSync(FILES) ? fs.readdirSync(FILES).sort() : []) {
  const want = entries(path.join(FILES, name));
  const file = path.join(TEST, `${name}.docx`);
  if (check) {
    const have = fs.existsSync(file) ? unzip(fs.readFileSync(file)) : [];
    const same = have.length === want.length
      && have.every((e, i) => e.name === want[i].name && e.data.equals(want[i].data));
    if (!same) {
      console.error(`test-files: test/${name}.docx does not hold test/files/${name}/ - run npm run test-files`);
      failed = true;
    }
  } else {
    fs.writeFileSync(file, zip(want));
  }
  docx[name] = fs.existsSync(file) ? fs.readFileSync(file) : Buffer.alloc(0);
}

const word = {};
for (const file of fs.existsSync(WORD) ? fs.readdirSync(WORD).filter((f) => f.endsWith('.docx')).sort() : []) {
  word[file.slice(0, -5)] = fs.readFileSync(path.join(WORD, file));
}

// ---- the test classes -------------------------------------------------------

function block(indent, header, files) {
  const pad = ' '.repeat(indent);
  const out = [`${pad}" BEGIN GENERATED${header}`, `${pad}CASE name.`];
  // the names of the documents, for a test that takes each of them
  out.push(`${pad}  WHEN \`*\`.`, `${pad}    result = \`${Object.keys(files).join(' ')}\`.`);
  for (const [name, bytes] of Object.entries(files)) {
    out.push(`${pad}  WHEN \`${name}\`.`);
    const pieces = bytes.toString('base64').match(/.{1,120}/g) ?? [''];
    pieces.forEach((piece, i) => out.push(`${pad}    result = ${i ? 'result && ' : ''}\`${piece}\`.`));
  }
  out.push(`${pad}ENDCASE.`, `${pad}" END GENERATED`);
  return out.join('\n');
}

const SRC = path.join(ROOT, 'src');
let blocks = 0;
for (const file of fs.readdirSync(SRC).filter((f) => f.endsWith('.testclasses.abap')).sort()) {
  const source = fs.readFileSync(path.join(SRC, file), 'utf8');
  const re = /^( *)" BEGIN GENERATED([^\n]*)\n[\s\S]*?^ *" END GENERATED$/gm;
  const next = source.replace(re, (all, pad, header) => {
    blocks++;
    const set = /files=word/.test(header) ? word : docx;
    return block(pad.length, header, set);
  });
  if (next === source) continue;
  if (check) {
    console.error(`test-files: src/${file} and test/ differ - run npm run test-files`);
    failed = true;
  } else {
    fs.writeFileSync(path.join(SRC, file), next);
  }
}

if (failed) process.exit(1);
console.log(`test-files: ${Object.keys(docx).length} documents of test/files, ${Object.keys(word).length} of test/word, `
  + `${blocks} blocks${check ? ', in sync' : ' written'}`);
