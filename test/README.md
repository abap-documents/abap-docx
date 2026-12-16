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
| `values.docx` | `{NUMBER}`, `{CUSTOMER-NAME}`, `{NAME}`, `{NOTE}` (bold) and `{ADDRESS}` in the body; `{NAME}` in a header, `{NUMBER}` in a footer, `{NAME}` in a footnote and in a text box (VML) | Values everywhere (3.2, 3.4) |
| `picture-bookmark.docx` | A bookmark `top`; then `{#T_ITEMS}` / a paragraph with the bookmark `item` around `{MATNR}` and an inline picture (`word/media/image1.png`, a 4 x 4 PNG made for this repository) / `{/T_ITEMS}` | Ids that must stay unique in a repeat (3.8) |
| `image.docx` | `Logo: ` and a picture with the alternative text `{LOGO}`; `{#T_ITEMS}` / `{MATNR} ` and a picture with the alternative text `{IMAGE}` / `{/T_ITEMS}`; the picture of both is the PNG of `picture-bookmark.docx` | Images in a template (4.1, 4.2) |
| `read.docx` | A title (style `Title`), a heading of two runs, a paragraph with a tab and a break, a paragraph with a hyperlink and a text box; a table of 3 x 3 whose first row merges two cells (`gridSpan`) and whose first column merges two rows (`vMerge`); a paragraph in a content control (`w:sdt`); `styles.xml`; `docProps/core.xml` with title, author, created and changed | Reading (5.1 - 5.4) |

Every hand-written document has the parts a document needs and nothing more:
`[Content_Types].xml`, `_rels/.rels` and `word/document.xml` with the page size A4, and
the parts its content refers to. The tests of the template build most of their templates
in the test class itself (`ltcl_data=>template( body )`); a file here is for what needs
parts of its own (headers, notes, an image) or a person to read.

## Saved by Word - needs a person

Word splits the text of a paragraph where nobody expects it, and writes much that a file
written by hand does not have (`w:rsid*` attributes, `mc:Ignorable` extensions, styles,
settings, theme, font table). A workflow cannot make such a file. **Until the files below
are here the tests run on the files written by hand.**

How to make them:

- Word for Microsoft 365, or Word 2021 or later; **File > Save As > Word Document
  (\*.docx)** - not "Strict Open XML Document", not compatibility mode.
- Start from a blank document (`Normal` template). Type the placeholders as they are given,
  in one go, with the spelling checker on - that the checker marks them is the point.
- Made-up data only. Use no picture, logo or font that is not free to pass on: a picture
  is a shape drawn in Word and saved as a picture, or an image made for this purpose.
- **Before saving, remove the personal information**: File > Info > Check for Issues >
  Inspect Document > "Document Properties and Personal Information" > Remove All. Where a
  title or an author is asked for below, type it after the inspection.
- Save under the name given into the folder **`test/word/`** of this repository, then run
  `npm run test-files` and commit both the file and the changed test classes.

| File (`test/word/`) | What to type | For |
| --- | --- | --- |
| `placeholder.docx` | `Dear {NAME},` - Enter - `Thank you for your order.` | One placeholder (0.6, 3.2) |
| `split.docx` | `Dear {NAME},` - then select the two letters `NA`, set them bold, and set bold off again; select `ME},` and set its language to German (Review > Language). Enter - `Thank you for your order.` | A placeholder Word stores in several runs (0.6, 3.1) |
| `table-row.docx` | `Delivery note {NUMBER}`; a table of 3 columns and 2 rows: `Item`, `Material`, `Quantity` / `{#T_ITEMS}{POSNR}`, `{MATNR}`, `{MENGE}{/T_ITEMS}`; below it `ACME GmbH` | A table row to repeat (0.6, 3.5) |
| `values.docx` | In the body `{NAME}`, `{CUSTOMER-NAME}` and `{ADDRESS}`; in the header `{NAME}`; in the footer `{NUMBER}`; a footnote holding `{NAME}`; a text box (Insert > Text Box) holding `{NAME}` | Values everywhere (3.2) |
| `formats.docx` | `{DATE:date}`, `{TIME:time}`, `{NETWR:amount:WAERS}`, `{MENGE:quantity:MEINS}`, `{RATE:number:2}`, each in a paragraph of its own | Formats (3.3) |
| `missing.docx` | `Dear {NAME}, {UNKNOWN}` | A placeholder without a component (3.4) |
| `repeat.docx` | `Items: {#T_ITEMS}{MATNR}, {/T_ITEMS}` in one paragraph; then the three paragraphs `{#T_ITEMS}` / `{POSNR} {MATNR}` / `{/T_ITEMS}`; then `{#T_ITEMS}`, a table of 2 columns and 1 row `{POSNR}`, `{MATNR}`, `{/T_ITEMS}` | Repeating text, paragraphs and a block with a table (3.5) |
| `repeat-nested.docx` | `{#T_ITEMS}` / `{MATNR}` / `{#T_SERIALS}` / `{SERNR}` / `{/T_SERIALS}` / `{/T_ITEMS}`, each in a paragraph of its own | A repeat inside a repeat (3.6) |
| `conditions.docx` | `{?NOTE}Note: {NOTE}{/NOTE}` in one paragraph; the three paragraphs `{!NOTE}` / `No note.` / `{/NOTE}`; a table of 1 column and 2 rows `Total` / `{?DISCOUNT}Discount {DISCOUNT}{/DISCOUNT}` | Conditions in their three shapes (3.7) |
| `picture-bookmark.docx` | `{#T_ITEMS}` / a paragraph `{MATNR}` holding a small picture (a shape drawn in Word, cut and pasted as a picture) and a bookmark on `{MATNR}` (Insert > Bookmark, name `item`) / `{/T_ITEMS}` | Ids that must stay unique in a repeat (3.8) |
| `image.docx` | A picture (as above) with the alternative text `{LOGO}` (right click > Edit Alt Text) | An image placeholder (4.1) |
| `image-repeat.docx` | `{#T_ITEMS}` / a picture with the alternative text `{IMAGE}` / `{/T_ITEMS}` | An image in a repeat (4.2) |
| `read.docx` | A title in the style Title, `Heading 1`, `Heading 2`, a paragraph; a table of 3 x 3 with the first two cells of the first row merged; the document properties Title `Delivery note` and Author `Example AG` (File > Info, after the inspection) | Reading text, tables and properties (5.1 - 5.4) |

The tests read every file of `test/word/` as soon as it is there: the package loads it and
writes it back unchanged (1.3). The tasks that fill a template read their file as well.
