# TODO

The tasks this repository is built by, in their order. [README.md](README.md) says what the
result is; this file says how to get there. It is written so that it can be worked through
without further questions.

## How to work with this list

- **One task, one pull request.** Tick the task in the same change.
- **In the order given.** A task may rely on everything above it.
- **Everything is in English**: code, comments, commit messages, documentation.
- **A task is done when its "Done when" holds and `npm test` is green.** Say which checks ran.
  What runs without an SAP system proves that the code parses, lints and runs under the
  transpiler - not that a system activates it.
- **Where a task leaves a choice open**, take the simplest that meets "Done when" and write the
  decision into `AGENTS.md`.
- **Names are fixed here**, see "Names". Do not invent others.
- **Do not widen the scope.** What README lists under "Not in scope" stays out.
- **A task marked "needs a person"** cannot be finished by a workflow alone. Do what can be
  done, say exactly what is missing, and go on with the next task.

## Names

| Object | Name | Contents |
| --- | --- | --- |
| Facade | `zabapdoc_cl_adoc_docx` | `fill( )`, `create( )`, `read( )` |
| Package | `zabapdoc_cl_adoc_docx_pkg` | The ZIP, parts, relationships, content types |
| Template | `zabapdoc_cl_adoc_docx_tpl` | Placeholders, repeating, conditions |
| Document | `zabapdoc_cl_adoc_docx_doc` | A new document |
| Reader | `zabapdoc_cl_adoc_docx_reader` | Text, tables, placeholders, properties |
| Context | `zabapdoc_cl_adoc_docx_context` | Copy of the context class of abap-util/technical-api |
| Exception | `zabapdoc_cx_adoc_docx_error` | Copy of the exception of abap-util/technical-api |

A class name has at most 30 characters. The prefix can be swapped as a whole later
(`npm run rename` checks that every class still lints after the swap) - so build with these.

## Rules that hold for every task

1. `main` is Standard ABAP from 7.50 on and ABAP Cloud; the branch `702` is generated. Never
   commit to `702`, never commit downported source to `main`.
2. Never `RETURNING` together with `EXPORTING` or `CHANGING` in one method.
3. **No SAP API in the classes.** Everything system-specific goes through
   `zabapdoc_cl_adoc_docx_context` (`zip_pack`, `zip_unpack`, `zip_get`, the XML reader, the
   conversions, the user's formats). A method it lacks is added in technical-api first, with
   its test there, and then taken over.
4. **No dependency.** abapGit installs this repository alone.
5. **What is not understood is kept.** A part, an element or an attribute of a template that the
   classes do not know goes into the result byte for byte. Never rebuild a document from what
   was parsed.
6. **Test files are made for this repository**: no document of a customer, no template of a
   vendor, no font that may not be passed on. Made-up data only (`ACME GmbH`, `Example AG`).
7. **Identifiers come from the specification** of the format (ECMA-376), not from memory:
   namespaces, content types, relationship types.
8. String literals use backticks; `xsdbool( )`; `NEW #( )`.
9. Every public method has ABAP Doc and a unit test.

## 0 - The repository

- [x] **0.1 Build setup.** Take the setup of
  [abap-documents/abap-pdf](https://github.com/abap-documents/abap-pdf) as the template: `package.json`
  with its scripts (`lint`, `lint:cloud`, `rename`, `auto_transpile`, `unit`, `test`,
  `downport`), `abaplint.jsonc`, `.github/abaplint/` (ABAP Cloud, 7.02, rename), `node/setup/`,
  `.abapgit.xml`, `.gitignore`.
  *Done when:* `npm ci && npm test` is green with one placeholder class under `src/`.
- [x] **0.2 Workflows.** The lints for Standard ABAP and ABAP Cloud, the rename check, the
  transpiled unit tests as `main` ships and after the downport, the push of the downport to the
  branch `702`, the lint of `702`. Every action pinned to a commit sha with the tag as a
  comment.
- [x] **0.3 The context class.** Take over `zabapdoc_cl_adoc_docx_context` and
  `zabapdoc_cx_adoc_docx_error` as copies from abap-util/technical-api, trimmed to the methods
  the classes here name - with `.github/scripts/vendor-context.mjs`, `.github/abap-util.json`
  and the workflow `sync` as in abap-pdf. The copies are never edited here.
- [x] **0.4 `LICENSES-THIRD-PARTY.txt`.** The notice and licence of technical-api for the copies.
- [x] **0.5 `AGENTS.md` and `CLAUDE.md`.** `AGENTS.md` is the single source of truth: what the
  repository is, the classes, the rules above, build and validation, the decisions taken.
  `CLAUDE.md` only points to it.
- [x] **0.6 Test files.** `test/` holds the templates and documents the tests read, with a list
  of what each is for. Start with files written by hand as XML and zipped by a script: a
  paragraph with one placeholder, the same placeholder split into three pieces with different
  formatting attributes, a table with a row to repeat.
- [ ] **0.7 Templates saved by Word** - *needs a person.* List in `test/README.md` which files
  are wanted (one per case of 0.6 and of the tasks below, saved by a current Word) and read
  them in the tests as soon as they are there. Until then the tests run on the files of 0.6.

## 1 - The package

- [x] **1.1 `zabapdoc_cl_adoc_docx_pkg=>load( xstring )`** opens the ZIP: `parts( )` lists the
  parts with their content type, `get( name )` returns the bytes of one, `rels( name )` the
  relationships of a part (id, type, target, external or not).
- [x] **1.2 Changing.** `set( name content )`, `add( name content content_type )`,
  `add_rel( part type target )` returning the new id, `remove( name )` with its relationships.
- [x] **1.3 `render( )`** returns the ZIP: `[Content_Types].xml` first, every part that was not
  changed byte for byte as it came in.
  *Done when:* a document loaded and rendered without a change is read by the tools of 2.2 as
  the same document, and a test shows an unknown part unchanged in the result. (The tools
  come with 2.2: until then the unit tests show the same parts and bytes, and the documents
  of 2.1 carry the original beside them for the comparison of the text.)

## 2 - The reference tools in a workflow

- [x] **2.1 `.github/scripts/docx-validate.mjs`** writes the documents of the unit tests into a
  folder with the transpiled classes.
- [x] **2.2 Workflow `docx_validate.yaml`.** For every file of 2.1: validate it against the
  schema of the format with a validator for Office Open XML, read its paragraphs and tables
  back with a library and compare them with a file of expected text beside it, convert it with
  LibreOffice headless and fail if that fails. Each tool at a pinned version.
  *Done when:* the workflow is green, and a document broken on purpose in a test run makes it
  red.

## 3 - Fill a template

- [x] **3.1 Join the pieces.** Within a paragraph, neighbouring runs are joined when a
  placeholder starts in one and ends in another: the text moves into the first, which keeps its
  formatting; runs that become empty are removed. Runs that hold no part of a placeholder are
  not touched. Proofing marks between the pieces are dropped.
  *Done when:* the split placeholder of 0.6 is found as one, and a paragraph without a
  placeholder is byte for byte what it was.
- [x] **3.2 `{NAME}`.** `zabapdoc_cl_adoc_docx=>fill( template data )` with `data` a structure
  or an object: every `{NAME}` in the body, in headers, footers, footnotes and text boxes is
  replaced by the value of the component, escaped for XML. A line break in the value becomes a
  line break of the document. A name with a dash reaches a component of a nested structure
  (`{CUSTOMER-NAME}`).
- [x] **3.3 Formats.** `{NAME:date}`, `{NAME:time}`, `{NAME:amount:WAERS}`,
  `{NAME:quantity:MEINS}` and the others the forms of abap-pdf know, with the same rules -
  through the context method those forms use.
- [x] **3.4 Missing names.** A placeholder without a component stays as it is.
  `fill( )` raises nothing for it; a second method `fill_with_log( )` returns an object with the
  document and the list of what was not replaced.
- [x] **3.5 Repeat.** `{#T_ITEMS}` ... `{/T_ITEMS}`: what is between them is repeated for every
  row of the table, with `{FIELD}` a component of the row. The shapes are tried in this
  order: both in one paragraph: the text between is repeated (also in a table cell). Both
  markers in one table row - in two cells, or in two paragraphs of one cell: the row is
  repeated and the markers go (their paragraphs stay). Otherwise the paragraphs and tables
  between the two markers are repeated, and the two paragraphs that held the markers go -
  they must have the same parent. An empty table leaves nothing.
  *Done when:* tests cover a table row, paragraphs, a block that holds a table, and an empty
  table.
- [x] **3.6 Nested repeat.** A repeat inside a repeat, for a table that is a component of the
  row. Two levels are tested.
- [x] **3.7 Conditions.** `{?NAME}` ... `{/NAME}` keeps what is between when `NAME` is not
  initial; `{!NAME}` ... `{/NAME}` when it is. The same three shapes as 3.5.
- [x] **3.8 What must stay valid.** Ids that have to be unique in a document - of pictures, of
  bookmarks - are renumbered in repeated parts. *Done when:* the validator of 2.2 accepts a
  document with a repeated picture and a repeated bookmark.

## 4 - Images in a template

- [x] **4.1 A picture with the alternative text `{NAME}`** is replaced by the image in the
  component `NAME` (an `xstring`): the bytes go in as a new part with its relationship, the
  size of the picture in the template is kept, the alternative text is emptied. PNG and JPEG;
  the type is read from the first bytes. An initial value removes the picture.
- [x] **4.2 In a repeat**: every row gets its own image.

## 5 - Read

- [x] **5.1 `zabapdoc_cl_adoc_docx=>read( xstring )`** returns the reader. `paragraphs( )`: the
  text of every paragraph of the body in order, with the name of its style. `text( )`: all of
  it as one string with line feeds.
- [x] **5.2 `tables( )`**: every table as rows of cells of text; merged cells give their text
  once and empty cells for the rest.
- [x] **5.3 `placeholders( )`**: the names a template uses, each with its kind (value, repeat,
  condition, image) and, for one inside a repeat, the table it belongs to - after joining the
  pieces as 3.1 does.
- [x] **5.4 `properties( )`**: title, author, created, changed - and `set_properties( )` on the
  facade for a document that is written.

## 6 - Create

- [x] **6.1 `zabapdoc_cl_adoc_docx=>create( )`** returns `zabapdoc_cl_adoc_docx_doc`; its
  `render( )` returns a valid, empty document with the page size A4 and the styles `Normal`,
  `Heading 1` to `Heading 3`, `Title` and a table style - all defined in the document itself,
  with a font every system has a substitute for.
- [x] **6.2 Text.** `paragraph( text )` with optional alignment and style, `heading( text level )`,
  `page_break( )`. Bold, italic and underline inside a text in the markup the forms of abap-pdf
  use (`<b>`, `<i>`, `<u>`).
- [x] **6.3 Tables.** `table( data )` for any internal table of flat rows: one column per
  component, a header row from optional column titles, optional widths and alignment, the
  values formatted as 3.3 does by their type.
- [x] **6.4 Lists.** `list( t_text )`, bulleted or numbered.
- [x] **6.5 Images.** `image( content width height )`, PNG and JPEG.
- [x] **6.6 Headers and footers.** `header( text )`, `footer( text )` with the fields page and
  number of pages.

*Done when (each):* the document is accepted by the validators of 2.2 and its text is what the
test expects.

## 7 - Documentation

- [x] **7.1 README.** Replace the plan by the documentation of what exists: fill, create, read,
  the placeholders, what is kept and what is not supported.
- [x] **7.2 A sample.** `zabapdoc_cl_adoc_docx_demo`: a template built by the classes
  themselves, its data, and the filled document - to try the library without a file.

- [x] Append reusable sections with nested item tables and optionally prune unreferenced media.
