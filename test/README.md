# Test files

The documents the unit tests read. All of them are made for this repository, with made-up
data only (`ACME GmbH`, `Example AG`) - no document of a customer, no template of a vendor,
no font.

## Written by hand

Each document is a folder `files/<name>/` that holds its parts as XML, written by hand.
`npm run test-files` (`.github/scripts/test-files.mjs`) zips every folder into
`<name>.docx` here and writes the documents, base64 encoded, into the test classes that
read them (between `" BEGIN GENERATED` and `" END GENERATED`); `npm test` fails when a
`.docx` or a test class is not in step with its folder. Change a part under `files/`, then
run `npm run test-files` - never change a `.docx` by hand.

| File | Holds | For |
| --- | --- | --- |
| `placeholder.docx` | A paragraph `Dear {NAME},` in one run, and a paragraph without a placeholder | One placeholder as Word stores it when nothing splits it |
| `split.docx` | The same placeholder in three runs - `Dear {`, `NA`, `ME},` - with different formatting (bold; bold with a language; bold with `noProof`) and proofing marks (`w:proofErr`) between them; then a paragraph of two runs without a placeholder | Joining the pieces of a placeholder (3.1); a paragraph without a placeholder stays byte for byte |
| `table-row.docx` | `Delivery note {NUMBER}`; a table of three columns with a header row and the row `{#T_ITEMS}{POSNR}` / `{MATNR}` / `{MENGE}{/T_ITEMS}` | A table row to repeat (3.5) |

Every hand-written document has the parts a document needs and nothing more:
`[Content_Types].xml`, `_rels/.rels` and `word/document.xml` with the page size A4.
