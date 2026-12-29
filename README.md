# abap-docx

Create, fill and read Word documents purely in ABAP – templates with placeholders, tables and
images as DOCX.

A letter, a contract, a certificate: the department writes it in Word, with its own layout and
its own wording, and the system fills in the data. Nobody has to learn a form tool, and a change
of the wording is a change of the document - not a transport.

This repository does that in plain ABAP: no Office on a server, no OLE, no cloud service. It runs
on ABAP Cloud and on Standard ABAP from 7.50 on; the branch `702` holds the same classes for
7.02. abapGit installs it alone - it has no dependency.

## Word Template Editor

Fill the placeholders in a sample Word template and download the completed DOCX.

**[Try it in the browser](https://abap-documents.github.io/app-docx-template-editor/)** without an SAP login.
For installation instructions and source code, see [app-docx-template-editor](https://github.com/abap-documents/app-docx-template-editor).

## In short

```abap
" a template - written in Word, or made by the classes themselves - filled with data
DATA(lv_docx) = zabapdoc_cl_adoc_docx=>fill( template = lv_template
                                              data     = ls_order ).

" a document without a template
DATA(lo_doc) = zabapdoc_cl_adoc_docx=>create( ).
lo_doc->heading( `Delivery note` ).
lo_doc->paragraph( |Order <b>{ ls_order-number }</b>| ).
lo_doc->table( data   = ls_order-t_items
               titles = VALUE #( ( `Item` ) ( `Material` ) ( `Quantity` ) ) ).
lo_doc->footer( text      = `Page {PAGE} of {PAGES}`
                alignment = `center` ).
lv_docx = lo_doc->render( ).

" what is in a document
DATA(lo_reader) = zabapdoc_cl_adoc_docx=>read( lv_docx ).
DATA(lt_paragraph)   = lo_reader->paragraphs( ).   " text and style of every paragraph
DATA(lt_table)       = lo_reader->tables( ).       " every table as rows of cells
DATA(lt_placeholder) = lo_reader->placeholders( ). " the names a template asks for
```

To try it without a file, call the class `zabapdoc_cl_adoc_docx_demo`: `template( )` builds a
delivery note with `create( )`, `data( )` gives made-up data for it, `document( )` fills the one
with the other. Save the bytes as a `.docx` and open them in Word or LibreOffice.

## Fill a template

`zabapdoc_cl_adoc_docx=>fill( template data )` returns the filled document;
`fill_with_log( template data )` returns an object whose `document( )` is the document and whose
`missing( )` lists every placeholder that stayed because the data has no value for it. The data
is a structure, or an object whose public attributes are the values.

| In the template | Does |
| --- | --- |
| `{NAME}` | The value of the component `NAME` of the data, escaped; a line break in it is a line break of the document, a tab a tab. `{CUSTOMER-NAME}` is a component of a component |
| `{NAME:date}`, `{NAME:time}`, `{NAME:number}`, `{NAME:number:2}` | The value in the user's date, time or number format - the formats of the forms of abap-pdf |
| `{NAME:amount:WAERS}`, `{NAME:quantity:MEINS}` | The amount with the decimals and the code of the currency in `WAERS`, the quantity with the unit in `MEINS`; `{NETWR:amount:EUR}` names the currency itself |
| `{#T_ITEMS}` ... `{/T_ITEMS}` | Repeats what is between them for every row of the table `T_ITEMS`; inside, `{FIELD}` is a component of the row, and a name the row does not have is taken from the data around it. In a table whose rows are values (a `string_table`), `{TABLE_LINE}` is the row. Repeats nest |
| `{?NAME}` ... `{/NAME}` | Kept when `NAME` is not initial (a table: has rows), removed otherwise |
| `{!NAME}` ... `{/NAME}` | Kept when `NAME` is initial |
| A picture with the alternative text `{NAME}` | Replaced by the image in `NAME` (an `xstring`, PNG or JPEG), in the size of the picture; an initial value removes the picture |

**Where the markers stand decides what is repeated or kept.** Both in one paragraph: the text
between them. Both in one table row - in two cells, or in two paragraphs of one cell: the row.
In two rows of one table: these rows and those between them.
Otherwise the paragraphs and tables between the two paragraphs that hold the markers, and those
two paragraphs go with everything in them - only a section break stays. An empty table leaves nothing.

**Placeholders in pieces.** Word stores a placeholder typed in one go often in several pieces,
because the spelling checker marked a part of it. `fill( )` puts the pieces together first; the
placeholder keeps the formatting of its first character.

The main document, its headers, footers, footnotes, endnotes and text boxes are filled. Ids that
must be unique in a document - of pictures, of bookmarks - are renumbered in repeated parts.
A template of Word (`.dotx`, `.dotm`) becomes a document. A content control bound to a document
property or to custom XML is no longer bound when a placeholder in it is filled: Word would show
the bound value again.

## Create a document

`zabapdoc_cl_adoc_docx=>create( )` returns a document of the page size A4 with the styles
Normal, Title, heading 1 to heading 3, List Paragraph and Table Grid, all defined in the document
itself, with the font Arial. Each method returns the document, so that calls can be chained.

| Method | Adds |
| --- | --- |
| `paragraph( text alignment style )` | A paragraph; alignment `left`, `center`, `right`, `justify`; a style id of `cs_style` |
| `heading( text level )` | A heading of level 1 to 3 |
| `page_break( )` | A page break |
| `table( data titles widths alignments )` | Any internal table of flat rows: a column per component, a header row from the titles, widths in millimetres, the values in the user's format by their type |
| `list( t_text numbered )` | A bulleted or a numbered list |
| `image( content width height )` | A PNG or a JPEG, its size in millimetres or by its pixels, no larger than the page between its margins |
| `header( text alignment )`, `footer( text alignment )` | The header and the footer of every page, aligned as a paragraph; `{PAGE}` and `{PAGES}` are the page number and the number of pages |

A text may carry `<b>`, `<i>`, `<u>` and `<br>` - the markup the forms of abap-pdf write. A
document made here can be the template of `fill( )`: its text may hold placeholders.

## Read a document

`zabapdoc_cl_adoc_docx=>read( docx )` returns the reader: `paragraphs( )` (the text of every
paragraph of the body with the name of its style), `text( )` (all of it), `tables( )` (every
table as rows of cells; a merged cell gives its text once), `placeholders( )` (the names a
template uses, with their kind - value, repeat, condition, image - and the table a name inside a
repeat belongs to) and `properties( )` (title, author, created, changed).
`zabapdoc_cl_adoc_docx=>set_properties( docx properties )` sets them.

## What is kept, what is not supported

- **What the classes do not know is kept**: a part, an element or an attribute of a template
  goes into the result as it came in. A document is changed where a placeholder is, never
  rebuilt from what was parsed.
- **Not supported**: the old binary format (`.doc`) and the form "Strict Open XML Document" (an
  error names it); macros, tracked changes, comments, fields
  and forms of Word are kept in a template, not created and not evaluated; pictures in the old
  VML form are not filled; layout - page breaks and line breaks - is Word's when the file is
  opened.
- **PDF**: converting a document to PDF is no part of this repository; see
  [abap-pdf](https://github.com/abap-documents/abap-pdf) for PDF in ABAP.

## How it is built

| Class | Does |
| --- | --- |
| `zabapdoc_cl_adoc_docx` | The facade: `fill( )`, `fill_with_log( )`, `fill_strict( )`, `create( )`, `read( )`, `set_properties( )` |
| `zabapdoc_cl_adoc_docx_pkg` | The package: the ZIP, its parts, relationships and content types - it knows nothing about Word |
| `zabapdoc_cl_adoc_docx_tpl` | Fills a template |
| `zabapdoc_cl_adoc_docx_doc` | A new document |
| `zabapdoc_cl_adoc_docx_reader` | Text, tables, placeholders and properties of a document |
| `zabapdoc_cl_adoc_docx_demo` | The sample: a delivery note built, filled and read without a file |
| `zabapdoc_cl_adoc_docx_context`, `zabapdoc_cx_adoc_docx_error` | Copies of the context class and the exception of [abap-util/technical-api](https://github.com/abap-util/technical-api), trimmed to what is needed: everything system-specific (the ZIP, UTF-8, the user's formats) goes through them |

[AGENTS.md](AGENTS.md) holds the rules and the decisions, [TODO.md](TODO.md) the tasks the
repository was built by.

## Checked without an SAP system

- abaplint at 7.50, as ABAP Cloud and downported to 7.02; the ABAP Unit tests under the
  transpiler, as `main` ships and after the downport.
- **Every document the tests write is opened by other programs** in a workflow: validated
  against the XML schemas of the format (ECMA-376), read back with python-docx and compared with
  the text the test expects, and converted to PDF by LibreOffice. A document that Word would
  call damaged fails there.

A green run proves that the file is valid and holds the text it should - not how it looks on a
page, and not that a system activates the classes.

**Templates saved by Word itself** are still wanted as test files: [test/README.md](test/README.md)
lists them. Until they are there, the tests run on files written by hand.

## License

MIT - see [LICENSE](LICENSE). Word is a name of its owner, used here to say which files this
repository reads and writes.

## Stop delivery when fields remain unresolved

Call `zabapdoc_cl_adoc_docx=>fill_strict( template = lv_docx data = ls_order )` to raise
`zabapdoc_cx_adoc_docx_error` if the rendered document has unresolved placeholders.
Use `fill_with_log( )` to inspect `missing( )` without raising. Test each conditional
branch with representative input because removed paragraphs and empty item blocks
cannot exercise all placeholders.

[Version history, public API and upgrade policy](CHANGELOG.md)

## 0.6.0

Append reusable sections with nested item tables and optionally prune unreferenced media.

Use `sections` on the document builder. Each section accepts a title, paragraph list and optional one-column nested table. Set dynamic headings with `header` and `footer` or fill placeholders in existing headers and footers. After filling a copy, call `prune_media` on the loaded package and render it again. The method returns the removed part names. It keeps ambiguous references, including matching ID substrings and numeric XML entities. It is not a redaction tool. Preserve the original and inspect the resulting document.

### Tagged controls

Run `python3 tools/controls.py input.docx` for a part-by-part inventory and warnings. For a trusted template, add `--values values.json --output new.docx` with a JSON object keyed by control tag. This optional offline preparation step supports text, ISO date, checkbox, combo and drop-down fields with existing text runs. It skips unrequested controls, rejects unknown keys and refuses bound or nested parents. Use an unsigned template and a new filename. Formatting of inserted text follows the first run. Verify custom symbols and date formatting in Word.
