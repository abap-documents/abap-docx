# abap-docx

Create, fill and read Word documents purely in ABAP – templates with placeholders, tables and
images as DOCX.

> **Status: in progress.** Built: the package (read and write the ZIP with its parts,
> relationships and content types) and filling a template - values, formats, repeated rows
> and blocks, conditions (`zabaputil_cl_util_docx=>fill( )` and `fill_with_log( )`). Not
> built yet: images in a template, reading a document, creating one without a template.
> The rest of this file is the plan; [TODO.md](TODO.md) is the list of tasks it is built
> by, in their order, with what is done ticked.

## What it is for

A letter, a contract, a certificate: the department writes it in Word, with its own layout and
its own wording, and the system fills in the data. Nobody has to learn a form tool, and a change
of the wording is a change of the document - not a transport.

This repository does that in plain ABAP: no Office on a server, no OLE, no cloud service.

## What it does

- **Fill a template**: a DOCX with placeholders goes in together with the data, the finished
  DOCX comes out.
- **Create** a document without a template: paragraphs, headings, tables, images, lists, headers
  and footers.
- **Read** a document: its text, its tables, its placeholders, its properties.

```abap
" the template, written in Word, with {NAME}, {DATE:date} and a table row of {#T_ITEMS}
DATA(lv_docx) = zabaputil_cl_util_docx=>fill( template = lv_template
                                              data     = ls_order ).

" a document without a template
DATA(lo_doc) = zabaputil_cl_util_docx=>create( ).
lo_doc->heading( `Delivery note` ).
lo_doc->paragraph( |Order { ls_order-number }| ).
lo_doc->table( ls_order-t_items ).
lv_docx = lo_doc->render( ).

" what is in a document
DATA(lt_text)  = zabaputil_cl_util_docx=>read( lv_docx )->paragraphs( ).
DATA(lt_field) = zabaputil_cl_util_docx=>read( lv_template )->placeholders( ).
```

## The placeholders

| In the template | Does |
| --- | --- |
| `{NAME}` | The value of the component `NAME` of the data |
| `{NAME:date}`, `{NAME:time}`, `{NAME:amount:WAERS}`, `{NAME:quantity:MEINS}` | The value in the user's format - the same formats as the forms of abap-pdf |
| `{#T_ITEMS}` ... `{/T_ITEMS}` | Repeats what is between them for every row of the table `T_ITEMS`; inside, `{FIELD}` is a component of the row. Both in one table row: the row is repeated |
| `{?NAME}` ... `{/NAME}` | Kept when `NAME` is not initial, removed otherwise |
| `{!NAME}` ... `{/NAME}` | Kept when `NAME` is initial |
| A picture with the alternative text `{NAME}` | Replaced by the image in `NAME`, in the size of the picture |

The data is a structure, or an object with public attributes. A line break in a value is a line
break in the document. A placeholder the data has no component for stays as it is and is
reported.

## How it is built

### A DOCX is a ZIP of XML files

| Part | Does |
| --- | --- |
| Package | The ZIP, the parts in it, their relationships and content types. Knows nothing about Word - a later library for another Office format can take it |
| Template | Finds the placeholders in the XML of a document, repeats and removes, puts the values in |
| Document | Builds the XML of a new document |
| Reader | Text, tables, placeholders and properties of a document |

### The one hard thing

Word splits a text into pieces of equal formatting, and it does so where nobody expects it: a
placeholder typed in one go is often stored in three pieces, because the spelling checker marked
a part of it. The template part puts the pieces of a paragraph together before it looks for
placeholders, and keeps the formatting of the first piece.

### No SAP API in the classes

What is system-specific - the ZIP, the user's date and number format - goes through a copy of
the context class of [abap-util/technical-api](https://github.com/abap-util/technical-api),
trimmed to what is needed. abapGit installs this repository alone.

### Releases

`main` runs on ABAP Cloud and on Standard ABAP from 7.50 on; the branch `702` is generated from
it.

## Checked without an SAP system

- abaplint at 7.50, as ABAP Cloud and downported to 7.02; the ABAP Unit tests under the
  transpiler.
- **Every document the tests write is opened by other programs** in a workflow: validated
  against the schema of the format, read back with a library that returns its paragraphs and
  tables, and converted by LibreOffice. A document that Word would call damaged fails there.

A green run proves that the file is valid and holds the text it should - not how it looks on a
page.

## Not in scope

- **The old binary format** (`.doc`).
- **Macros, tracked changes, comments, fields and forms** of Word: kept as they are in a
  template, not created and not evaluated.
- **Layout**: page breaks and line breaks are Word's when the file is opened.
- **PDF output**: converting a document to PDF with
  [abap-pdf](https://github.com/abap-util/abap-pdf) is a later step and a project of its own.

## Steps

1. **Package**: read and write the ZIP with its parts, relationships and content types.
2. **Fill a template**: values, formats, repeated rows and blocks, conditions.
3. **Images** in a template.
4. **Read**: text, tables, placeholders, properties.
5. **Create** without a template.
6. **Headers, footers, several sections.**

## Open questions

- **Templates saved by Word itself** are needed as test files, and a workflow cannot make them.
  Who provides them, and which variants (versions, languages of the spelling checker)?
- **Where templates are kept** in a system - the caller's business, or a store of this
  repository?
- **Nested tables**: a repeated row inside a repeated block - how deep?
- **Rich values**: may a value carry bold and italic, in the markup the forms of abap-pdf use?

## License

MIT - see [LICENSE](LICENSE). Word is a name of its owner, used here to say which files this
repository reads and writes.
