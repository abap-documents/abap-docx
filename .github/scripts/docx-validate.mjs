#!/usr/bin/env node
/*
 * docx-validate - the documents the unit tests write, for the reference
 * tools of the workflow docx_validate.
 *
 * The unit tests check the XML the classes write; whether Word and the
 * others can open a document only those programs can say. This script
 * writes the documents with the transpiled classes (run `npm run
 * auto_transpile` first) into a folder. They come from the local test
 * classes named ltcl_output: every test include that has one gives its
 * documents( ) - name, document, the text the tools must read, and the
 * document it was made from without a change. For each document it writes
 *
 *   <name>.docx      the document
 *   <name>.txt       the text the tools must read in it, a line per
 *                    paragraph of the body, a table row as | cell | cell |
 *   <name>.in.docx   the document it was made from, when the tools must
 *                    read the same text in both (load and render alone)
 *   <name>.props     the core properties the tools must read, a line each:
 *                    title=..., author=... (where the class gives them)
 *
 *   node .github/scripts/docx-validate.mjs <folder>
 *
 * The workflow docx_validate.yaml checks every file with
 * .github/scripts/docx-check.py and converts it with LibreOffice.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..');
const folder = process.argv[2];
if (!folder) {
  console.error('usage: node .github/scripts/docx-validate.mjs <folder>');
  process.exit(2);
}
const output = path.join(ROOT, 'node', 'output');
if (!fs.existsSync(path.join(output, 'init.mjs'))) {
  console.error('docx-validate: run npm run auto_transpile first');
  process.exit(2);
}

const init = await import(pathToFileURL(path.join(output, 'init.mjs')).href);
await init.initializeABAP();

fs.mkdirSync(folder, { recursive: true });
const project = path.join(output, 'project');
let count = 0;
for (const file of fs.readdirSync(project).filter((f) => f.endsWith('.testclasses.mjs')).sort()) {
  const module = await import(pathToFileURL(path.join(project, file)).href);
  if (!module.ltcl_output) continue;
  for (const row of (await module.ltcl_output.documents()).array()) {
    const doc = row.get();
    const name = doc.name.get();
    if (!/^[a-z0-9][a-z0-9-]*$/.test(name)) throw new Error(`docx-validate: the name ${name} is no file name`);
    if (fs.existsSync(path.join(folder, `${name}.docx`))) throw new Error(`docx-validate: ${name} twice`);
    fs.writeFileSync(path.join(folder, `${name}.docx`), Buffer.from(doc.docx.get(), 'hex'));
    const text = doc.text.array().map((line) => line.get());
    if (text.length) fs.writeFileSync(path.join(folder, `${name}.txt`), `${text.join('\n')}\n`);
    const props = doc.properties ? doc.properties.array().map((line) => line.get()) : [];
    if (props.length) fs.writeFileSync(path.join(folder, `${name}.props`), `${props.join('\n')}\n`);
    if (doc.original.get()) fs.writeFileSync(path.join(folder, `${name}.in.docx`), Buffer.from(doc.original.get(), 'hex'));
    count++;
    console.log(`docx-validate: ${name}.docx (${file.replace('.testclasses.mjs', '')})`);
  }
}
if (!count) {
  console.error('docx-validate: no documents - no test class ltcl_output gives any');
  process.exit(1);
}
console.log(`docx-validate: ${count} documents in ${folder}`);
