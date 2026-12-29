# AGENTS.md

Single source of truth for whoever changes this repository: Word documents (DOCX) in plain
ABAP - templates with placeholders filled, documents created and read, without Office on a
server, OLE or a cloud service. [README.md](README.md) says what the result is,
[TODO.md](TODO.md) lists the tasks it is built by, in their order. Everything is in English:
code, comments, commit messages, documentation.

## The classes

| Object | Name | Contents |
| --- | --- | --- |
| Facade | `zabapdoc_cl_adoc_docx` | `fill( )`, `create( )`, `read( )` |
| Package | `zabapdoc_cl_adoc_docx_pkg` | The ZIP, parts, relationships, content types |
| Template | `zabapdoc_cl_adoc_docx_tpl` | Placeholders, repeating, conditions |
| Document | `zabapdoc_cl_adoc_docx_doc` | A new document |
| Reader | `zabapdoc_cl_adoc_docx_reader` | Text, tables, placeholders, properties |
| Sample | `zabapdoc_cl_adoc_docx_demo` | A template built by the classes, its data, the filled document |
| Context | `zabapdoc_cl_adoc_docx_context` | Copy of the context class of abap-util/technical-api |
| Exception | `zabapdoc_cx_adoc_docx_error` | Copy of the exception of abap-util/technical-api |

The names are fixed by TODO.md; do not invent others. A class or interface name has at most
30 characters, a table name at most 16. The prefix can be swapped as a whole
(`npm run rename` checks that every class still lints after the swap
`zabapdoc_<type>_adoc_` -> `znamespace_<type>_`).

## What it needs: the context class

The classes reach the system only through a context class and raise one exception - both
are technical-api's, and this repository carries copies:

| Here | Master in technical-api |
| --- | --- |
| `zabapdoc_cl_adoc_docx_context` - trimmed to what the classes here name | `zabaputil_cl_util_util_context` |
| `zabapdoc_cx_adoc_docx_error` | `zabaputil_cx_util_util_error` |

- **The copies are never edited here.** A fix or a method the classes need is made in
  technical-api (with its test there) and taken over with
  `npx adoc-vendor-context <technical-api checkout>`: it keeps the members
  the classes here and their tests name (`zabapdoc_cl_adoc_docx_context=>name`), the
  `class_constructor` and everything those name in turn, under the names of this
  repository. Then move `commit` in `.github/abap-util.json` to the technical-api commit
  they were taken from.
- Before writing a system call, look it up in technical-api's `API.md` (ZIP, UTF-8, the
  XML reader, RTTI, the user's formats are there). Run the script again whenever a class
  here names a new member of the context class - the copy holds only what is named.
- The workflow `sync` checks the copies against that commit with technical-api's
  `sync-check` (a change made only here fails) and reports what its `main` has more.
- Nothing else is a dependency: abapGit installs this repository alone.

### Needed in technical-api

What the classes here need and the context class lacks. Until it is added there (with its
test) and taken over, it lives in ONE class of this repository, `zabapdoc_cl_adoc_docx_sys`,
one small method per missing call - no system call anywhere else. Each entry names the
signature it should get in technical-api.

- (none yet)

## The work of others

`LICENSES-THIRD-PARTY.txt` lists what of the work of others is **in** this repository, with
its notice and its licence. **Whoever takes something over adds it there in the same
change.** What the documents are only checked with in a workflow (the validator, the reading
library, LibreOffice) is downloaded there at a pinned version with a checksum, is no part of
the repository and is not listed.

- **No font is shipped**, and no file that may not be passed on.
- **Test files are made for this repository**: no document of a customer, no template of a
  vendor. Made-up data only (`ACME GmbH`, `Example AG`).
- The text of the specification (ECMA-376) is not copied into code or documentation; its
  identifiers (namespaces, content types, relationship types) are facts and are used.

## Build & Validation

```bash
npm ci
npm run lint                  # Standard ABAP (v750)
npm run lint:cloud            # ABAP Cloud
npm run rename                # the prefix swap: zabapdoc_<type>_adoc_ -> znamespace_<type>_, 0 issues
npm run auto_transpile        # ABAP -> JS
npm run unit                  # the unit tests in Node.js
npm test                      # all of the above, and the test files in step
npm run test-files            # test/files/*/ into test/*.docx and into the test classes
npm run downport              # rewrites src/ to 7.02 syntax - never commit the result
```

**Test files.** The documents the unit tests read are under `test/` (see `test/README.md`):
written by hand as XML parts in `test/files/<name>/` and zipped by `npm run test-files`
(`.github/scripts/test-files.mjs`) into `test/<name>.docx`; the documents saved by Word go
to `test/word/`. An ABAP unit test cannot read a file of the repository (abapGit installs
`src/` only), so the script writes every document, base64 encoded, into each test class
that holds the lines `" BEGIN GENERATED` and `" END GENERATED` (`files=word` behind BEGIN
GENERATED takes those of `test/word/`). `npm test` fails when a `.docx` does not hold its
folder or a test class differs. Never change a `.docx` of `test/` or a generated block by
hand.

**The documents for the reference tools.** `node .github/scripts/docx-validate.mjs
<folder>` (after `npm run auto_transpile`) writes the documents the unit tests make into
the folder. They come from the local test classes named `ltcl_output`: every test include
that has one gives its `documents( )` - a name, the document, the text the tools must read
in it (a line per paragraph of the body, a table row as `| cell | cell |`) and, for a
document only loaded and rendered, the document it was made from. The script writes
`<name>.docx`, `<name>.txt` and `<name>.in.docx`. A new document for the tools is added to
an `ltcl_output`, and nowhere else.

`npm run downport` rewrites `src/` in place: run it on a copy, or restore `src/` with git
afterwards.

CI on every pull request and push to `main`: the lints for Standard ABAP and ABAP Cloud
(`ABAP_STANDARD`, `ABAP_CLOUD`), the rename check (`test_rename`), the transpiled unit tests
twice (`test_unit`: as `main` ships and after the downport, linted at v702), the tests of
`tools/controls.py` (`Content controls`) and `sync`.
`auto_downport` pushes the downport to the branch `702` on every push to `main`, `ABAP_702`
lints it. Every action is pinned to a commit sha with the tag as a comment.

`docx_validate` (pull request and push to `main`) writes the documents of
`docx-validate.mjs` and checks each with `.github/scripts/docx-check.py`: the package
(content types, relationships and their targets, a main document), every part of XML
against the XML schemas of ECMA-376 5th edition - Part 4 (Transitional, the form Word
writes) and Part 2 (packaging) - after the rules of Markup Compatibility (Part 3), the ids
that must be unique in a document (drawings, bookmarks), and the paragraphs and tables of
the body read back with python-docx and compared with `<name>.txt` or with the text of
`<name>.in.docx`. Then LibreOffice converts every document to PDF headless; one it cannot
convert fails. Every run also hands the checks six documents broken on purpose
(`.github/scripts/docx-broken.py`: schema, text, ids, package, properties, a ZIP cut
off) and fails
unless every one is rejected. Each tool is downloaded at a pinned version with its sha256:
the zips of ECMA-376 Part 2 and Part 4 from ecma-international.org, `xml.xsd` from
w3.org, LibreOffice 26.2.7.3 from the archive of The Document Foundation (unpacked, not
installed), and python-docx 1.2.0 with lxml and typing-extensions from PyPI
(`.github/scripts/docx-check.requirements.txt`, `--require-hashes`). To move a tool:
change version, URL and sha256 together, and say so in the change. A green run proves
that the file is valid and holds the text it should - not how it looks on a page.

Locally: `python -I .github/scripts/docx-check.py --schemas <folder> <folder of documents>`
with a folder holding `transitional/` and `opc/` (the schemas out of the two zips) and
`xml.xsd`.

What runs without an SAP system proves that the code parses, lints and runs under the
transpiler - not that a system activates it. Say which checks ran.

## Rules

1. **Releases**: `main` is Standard ABAP from 7.50 on and ABAP Cloud; the branch `702` is
   generated - never commit to it, never commit downported source to `main`. No statement
   that only one of the two language versions knows.
2. **Never `RETURNING` together with `EXPORTING` or `CHANGING`** in one method
   (`mix_returning`): it does not compile before 7.40.
3. **No SAP API in the classes** - everything system-specific goes through
   `zabapdoc_cl_adoc_docx_context` (`zip_pack`, `zip_unpack`, `zip_get`, the XML reader,
   the conversions, the user's formats); a method it lacks goes to technical-api (see
   "Needed in technical-api").
4. **No dependency** - abapGit installs this repository alone. What is taken over from a
   sibling is a renamed copy, with its notice in `LICENSES-THIRD-PARTY.txt` in the same
   change.
5. **What is not understood is kept.** A part, an element or an attribute of a template
   that the classes do not know goes into the result byte for byte. Never rebuild a
   document from what was parsed.
6. **Test files are made for this repository** (see "The work of others").
7. **Identifiers come from the specification** of the format (ECMA-376), not from memory:
   namespaces, content types, relationship types. Each one is listed under "Where the
   identifiers come from" with its source.
8. String literals use backticks; `xsdbool( )`; `NEW #( )`.
9. Every public method has ABAP Doc and a unit test.
10. **One task, one change**, in the order of TODO.md, the task ticked in the same change.
    Where a task leaves a choice open, take the simplest that meets its "Done when" and
    write the decision under "Decisions".
11. Do not widen the scope: what README lists under "What is kept, what is not supported" as
    not supported stays out.
12. No file, comment or commit names who wrote it or how; no personal names, e-mail
    addresses or account names; sample data is made up.

## Decisions

Choices TODO.md left open, and what was taken.

- **The package (1.1)**: a part is named as in the ZIP, without a leading slash
  (`word/document.xml`); a leading slash is taken too, and names are compared without
  regard to case (ECMA-376 Part 2 compares part names that way). The empty name stands
  for the package: `rels( )` returns the relationships of `_rels/.rels`. A relationship
  carries, beside id, type, target and `external`, the name of its target part resolved
  against its source (`part`), so that a caller does not resolve `../` itself.
  `parts( )` leaves out `[Content_Types].xml` (it is no part) and the folders of the ZIP;
  a part without an Override and without a Default for its extension has an empty
  content type. `has( )` and `get_text( )` (the part read as UTF-8) were added for the
  callers. The ZIP is unpacked at once with `zip_unpack`.
- **Changing the package (1.2)**: `add( )` writes an Override into
  `[Content_Types].xml` only when the Default of the extension does not give the content
  type already; `[Content_Types].xml` and a relationships part are changed by putting an
  element in before the close tag of the root (or by opening an empty root), or by
  cutting one out - the rest of their text stays as it was. `add_rel( )` creates the
  relationships part of a source that has none and returns `rId` with one more than the
  highest number of an id of that form. `remove( )` takes the Override of the part, its
  own relationships part and every internal relationship of another part whose target
  resolves to it; an external relationship with the same text as target stays.
  `[Content_Types].xml` cannot be removed. `set_text( )` writes UTF-8.
- **The sample (7.2)**: `zabapdoc_cl_adoc_docx_demo` has three static methods -
  `template( )` (a delivery note built with `create( )`: header, footer with the page
  fields, an address with line breaks, a date, a title, a table of one row of placeholders
  that `{#T_ITEMS}` ... `{/T_ITEMS}` repeat, a condition), `data( )` (made-up data, `ACME
  GmbH` to `Example AG`) and `document( )` (the one filled with the other). It implements
  no interface of the system to be run from a development tool - that would be an SAP API
  in a class; a caller saves the bytes.
- **Headers and footers (6.6)**: `header( text alignment )` and `footer( text alignment )`
  set one default header and footer for every page (`word/header1.xml`, `word/footer1.xml`,
  relationships `rIdHeader`, `rIdFooter`, referenced from the `w:sectPr`); a second call
  replaces the text. `{PAGE}` and `{PAGES}` in the text become the simple fields `PAGE` and
  `NUMPAGES`, formatted by the markup around them (Part 1, 17.16.5.44 and .42) with `1` as
  their last value; the rest is text with markup. They are converted when the document is
  made, so that a template made here can still carry placeholders for `fill( )` in its
  header. The alignment takes the values of `paragraph( )`.
- **Images (6.5)**: `image( content width height )` puts an inline drawing (`wp:inline`)
  into a paragraph of its own. PNG and JPEG are told by their first bytes; their size in
  pixels is read from the header chunk of a PNG and from the start of frame of a JPEG.
  Width and height are millimetres (`ty_mm`), written as EMU (36000 a millimetre); without
  either the image has its pixels at 96 dpi (9525 EMU a pixel), scaled down to the 160 x 247 mm
  between the margins when it is larger, with one of them the other keeps the proportion. The image goes to `word/media/image<n>.png` (or `.jpeg`) with the
  relationship `rIdImage<n>` and `wp:docPr id` n; the content types come as Defaults of the
  extensions. Other bytes raise.
- **Lists (6.4)**: `list( t_text numbered )` writes a paragraph per text with the style
  `ListParagraph` and a `w:numPr`. `word/numbering.xml` (with its content type and
  relationship) is written only when the document has a list: two abstract definitions of
  one level - a bullet (U+2022, written as the character reference `&#8226;`, so that the
  source holds ASCII only) and decimal `%1.` - and a `w:num` per list; a numbered list has
  a `w:startOverride` of 1, so that every numbered list starts at 1. An empty list adds
  nothing.
- **Tables (6.3)**: `table( data titles widths alignments )`. The columns are the components
  of the row type (`rtti_get_t_attri_by_any`); a component that is a structure, a table or a
  reference is left out - also in a table without rows, whose header row has the columns a
  filled one has; rows without components (a `string_table`) give one column. Rows with no
  value at all (nothing but such components, or a table of tables) raise. A value is shown as
  `conv_get_text_by_user` shows a date, a time or a number - the rule of the formats date,
  time and number of 3.3 without decimals given; any other value as `|{ value }|`, never read
  as markup, a line feed a line break. Widths are millimetres (`ty_mm`, one decimal), written
  as twips; columns without a width (none given, or an initial one) share the 160 mm between
  the margins as if no column had one. A number is aligned right, any other value left,
  unless `alignments` says left, center or right for the column. Titles give a bold header
  row, a line feed in one a line break, marked `w:tblHeader` (repeated on every page). The
  table has the style `TableGrid`. No rows and no titles add nothing; a body that ends with a
  table gets an empty paragraph behind it.
- **Text (6.2)**: `paragraph( text alignment style )`, `heading( text level )` and
  `page_break( )` return the document, so that calls can be chained. Alignment is `left`,
  `center`, `right` or `justify` (written as `both`), case-insensitive; any other raises.
  The style is a style id (`cs_style`) and is written as it is given. A level below 1 is
  1, above 3 is 3. The markup is that of abap-pdf's forms: `<b>`, `<i>`, `<u>` and their
  ends, nested, counted (an end without its start is ignored), `<br>`, `<br/>` and a line
  feed for a line break (`w:br` in a run of its own); a `<` of anything else is text.
  Every `w:t` is written with `xml:space="preserve"`.
- **Create (6.1)**: `zabapdoc_cl_adoc_docx=>create( )` returns a new
  `zabapdoc_cl_adoc_docx_doc`; `render( )` writes the package from scratch with the
  context's `zip_pack`: `[Content_Types].xml`, `_rels/.rels`, `word/document.xml`, its
  relationships and `word/styles.xml` - the parts a later task needs (numbering, headers,
  images) only when they are used. The page is A4 with margins of 2.5 cm (1417 twips). The
  styles have the ids `Normal`, `Title`, `Heading1` to `Heading3`, `ListParagraph` and
  `TableGrid` (with `TableNormal`, `DefaultParagraphFont`) and the names Word gives them
  (`heading 1`, `Table Grid`); the font is Arial at 11 pt, named in the document defaults -
  a font every system that shows a document has a substitute for. No font is embedded. An
  empty body gets one empty paragraph, as a document Word writes has.
- **Properties (5.4)**: `properties( )` of the reader reads `dc:title`, `dc:creator`,
  `dcterms:created` and `dcterms:modified` of the core properties part the package
  relationship `core-properties` names (Part 2, 8.2), by their local names; the dates go
  through `time_get_stampl_by_iso` into a `timestamp` (UTC, without a fraction of a second)
  and stay initial when they cannot be read. `zabapdoc_cl_adoc_docx=>set_properties( docx
  properties )` writes the fields that are not initial: an element there gets the new text, a
  missing one is put in before the end of the root with its namespace declared on it
  (`xsi:type="dcterms:W3CDTF"` for the dates, written by `time_get_iso_by_stamp`); a package
  without the part gets `docProps/core.xml` with its content type and relationship. The type
  is `zabapdoc_cl_adoc_docx_reader=>ty_s_properties`. The workflow compares title and author
  with python-docx where a test names them (`<name>.props`).
- **Placeholders (5.3)**: `placeholders( )` reads the parts `fill( )` fills, each after
  `zabapdoc_cl_adoc_docx_tpl=>join( )`, in the order of the parts and of their text. A
  placeholder is listed once per name, format, kind and table, with its name as written
  (`CUSTOMER-NAME`), its format behind the first colon (`amount:WAERS`) and its kind:
  `value`, `repeat` (`{#..}`), `condition` (`{?..}` and `{!..}`) or `image` (a picture whose
  alternative text is `{NAME}`). `table` is the name of the innermost repeat open where it
  stands - for a repeat inside a repeat the outer table. An end marker is no name; one
  without its start closes nothing.
- **Tables (5.2)**: `tables( )` takes the `w:tbl` of the body (also in a content control)
  as a table of rows (`ty_t_table`), a row as a `string_table` of cells. The text of a cell
  is that of its paragraphs with a line feed between two; a table inside a cell is not
  read into it. A cell with `w:gridSpan` n gives its text and n - 1 empty cells; a cell with
  `w:vMerge` other than `restart` is empty - the text stands once, in the cell that starts
  the merge.
- **Reading (5.1)**: `zabapdoc_cl_adoc_docx=>read( )` returns the reader. A paragraph of the
  body is a `w:p` that stands in `w:body`, also inside a content control (`w:sdt`) of the
  body; paragraphs of tables, text boxes, headers and notes are not. Its text is the text of
  its `w:t` (references resolved), a `w:tab` a tab character, a `w:br` or `w:cr` a line feed,
  a `w:noBreakHyphen` a hyphen; text boxes inside it, what a revision deleted or moved away
  (`w:del`, `w:moveFrom`) and its properties (`w:pPr`, whose tab stops are `w:tab` as well)
  are no part of it. The style is the name `styles.xml` gives the `w:pStyle` (as written
  there: Word writes `heading 1`), for a paragraph without one the name of the default
  paragraph style, for an id `styles.xml` does not have the id. `text( )` joins the
  paragraphs with a line feed. The tree of the tags (`xml_nodes( )`) and the prefix of a
  namespace (`xml_prefix( )`) moved from the template class into the package class for that,
  and both classes use them.
- **The XML scanner (1.1)**: the classes never rebuild a document from what was parsed
  (rule 5), so they work on the text: `zabapdoc_cl_adoc_docx_pkg=>xml_tags( )` returns
  every tag with its offset, length, name and kind (open, close, empty, other), and
  `xml_attr( )` the value of an attribute of one tag. It lives in the package class
  because the names are fixed and the package is the class every other one uses; it is
  not an XML parser - it does not check that the document is well-formed beyond tags
  that are not closed.
- **Images (4.1)**: a picture is a `w:drawing` whose `wp:docPr` has the alternative text
  (`descr`) `{NAME}`; the value must be an `xstring`. PNG and JPEG are told by their first
  bytes (`89 50 4E 47 0D 0A 1A 0A`, `FF D8 FF`); any other value, a value that is no
  `xstring` and a name without a component leave the picture and list `{NAME}` in
  `missing( )`. The image goes into `media/image_filled<n>.png` (or `.jpeg`) beside the part
  being filled, with a relationship of the type `image` of that part; every `r:embed` of
  the drawing points to it, `wp:extent` and the rest of the drawing stay as they are, and
  `descr` is emptied, also that of `pic:cNvPr`. What the `a:blip` says about the old image goes:
  its extensions (the SVG Word shows in place of the PNG, the original of an artistic effect)
  and a link to a file (`r:link`). A drawing without a picture (a chart, a shape) takes no
  image and is listed. An initial value removes the `w:drawing`, and its run when the run
  held nothing else. The image of the template and its relationship stay. VML pictures
  (`v:imagedata`) are not filled.
- **Images in a repeat (4.2)**: no code of its own - the pictures of a block are filled
  with the rest of a copy, with the row as the innermost data, so every row gets a part of
  its own (also when two rows hold the same bytes); the drawing ids of the copies are made
  unique by 3.8.
- **Unique ids (3.8)**: after all parts are filled, the parts are read in order, and a
  drawing id (`wp:docPr/@id`, Part 1 20.4.2.5) or a bookmark id (`w:bookmarkStart/@w:id`,
  17.13.6.2) seen before gets the highest id in use plus one; the `w:bookmarkEnd` that
  follows with the old id gets the new one. A bookmark name used before (compared without
  regard to case) gets `_2`, `_3` ... behind it, cut to the 40 characters Word takes. The
  first one keeps its id and name, so a template that is not repeated stays as it is.
  A bookmark that starts in a repeat and ends behind it - or the other way round - has one half
  in every copy: the first copy keeps it, the others lose it (`pair_bookmarks( )`).
  A half that would go alone - its other half stands outside of what a block removes - stays
  where the block was (`left_over( )`), so a removed block opens or closes no bookmark.
  `w14:paraId` and the ids of VML shapes are not renumbered - the schemas and the checks
  of 2.2 do not ask for it, and nothing showed that a reader does.
- **Conditions (3.7)**: `{?NAME}` keeps its content when the value of `NAME` is not
  initial, `{!NAME}` when it is - a table is initial without rows, an object reference
  when it is not bound. The shapes, the end marker `{/NAME}`, nesting and what stays when
  `NAME` is no component are those of the repeat; the content kept is filled with the same
  data.
- **Nested repeat (3.6)**: no code of its own - a block is expanded by filling its content
  once per row with the row as the innermost data, and that filling finds the markers of
  the inner table like any other. Every shape may hold every shape; the tests run two
  levels (paragraphs in paragraphs, text in a repeated row, a block that holds a table
  whose rows repeat, a block in a block of one paragraph). The content of a block that
  stood in one paragraph is runs without a paragraph around them: markers there count
  as standing in one paragraph.
- **Repeat (3.5)**: the first start marker that has an end of its name, data and a shape is
  expanded; markers of the same name nest. The shapes are tried in the order of the TODO:
  both markers in one paragraph (each is first cut into a run of its own, with the run
  properties of the run it stood in; the runs between them are repeated - they must be
  siblings), both in one table row (even in two paragraphs of one cell: the row is repeated,
  the text of the markers goes and their paragraphs stay - so a table of one column repeats
  its row), both in two paragraphs of one parent (what stands between them is repeated, the
  two paragraphs go; a section break in one of them stays as a paragraph of its own), both in
  two rows of one table (the rows from the one to the other are repeated). Inside, a name is looked up in the row first, then in the data around
  it. A start marker without an end, without a table of its name, or where no shape fits
  stays as it is and is listed by `missing( )` with its end. After filling, a table without a
  row goes (one in a content control counts), and a cell whose content does not end with a
  paragraph (the end of a bookmark behind it is no content) - or a header, footer, note or
  text box, or a content control beside paragraphs, without one - gets an empty paragraph (`tidy`). The blocks of a part are expanded
  in place from the front, each within the paragraph, the row or the paragraphs of its markers
  (`block_ranges( )`; blocks that share a row are one range), so that a part with many blocks is
  not read again for each; what a block became is filled already and is left out when the
  values of the part are put in, so a value is never read as a placeholder. A text that loses
  a marker in a row gets `xml:space="preserve"`, so a blank beside the marker stays.
- **Missing names (3.4)**: `fill_with_log( )` of the facade returns the object of
  `zabapdoc_cl_adoc_docx_tpl=>fill( )`: `document( )` is the filled document, `missing( )`
  every placeholder that stays because the data has no value for it - no component, a
  value that does not fit its format, a format the class does not know - once, as it is
  written with its braces (`{UNKNOWN}`, `{TEXT:date}`), in the order the filling meets
  them: part by part, and in a part the content of a block before the text around it. `fill( )` returns `fill_with_log( )->document( )` and raises nothing for a
  missing name.
- **Formats (3.3)**: `date`, `time`, `number[:decimals]`, `amount:currency` and
  `quantity:unit` - the formats the forms of abap-pdf know, with their rules, through
  `conv_get_text_by_user` of the context class: a date in a text or number field is taken
  when it is eight digits, a time when it is six; an empty text (or one of blanks) is an
  empty date, as an initial date is, and such a text is an empty time; the currency or unit
  of the option is the value of the component it names (innermost data first), else the
  option as written; an amount or a quantity gets its code behind a blank. A value that is no
  date or time for these formats, a `number` option that is no number of two digits at most,
  and a format this class does not know leave the placeholder as it is. The tests compare
  with what `conv_get_text_by_user` itself returns, so they hold for any user format.
- **Values (3.2)**: `zabapdoc_cl_adoc_docx_tpl=>fill( template data )` returns the
  filled template as an object (`document( )` is the DOCX) - the object `fill_with_log( )`
  of 3.4 returns; the facade's `fill( )` returns the DOCX. The parts filled: the main
  document (the target of the relationship `officeDocument` of the package) and the
  targets of its relationships `header`, `footer`, `footnotes` and `endnotes`; text boxes
  are in these parts. A name is looked up as abap-pdf's forms look it up: upper case,
  split at `-` into the components of components; an object gives its public instance
  attributes, not its private ones and no constant. A structure, a table or a reference is
  no value and leaves the placeholder; `TABLE_LINE` is a row that is a value itself. The value is `|{ value }|`, escaped with
  `c_escape_xml`; a line break (`\n`, `\r\n` or `\r`) ends the `w:t`, a `w:br` follows and a
  new `w:t` starts in the same run; a tab is a `w:tab` in the same way. A content control
  around a placeholder loses its `w:dataBinding` and `w:showingPlcHdr` (`unbind( )`), as Word
  puts the bound value over the content when it opens the document; nothing is unbound in a part
  in which nothing was put. The content type of a template (`.dotx`, `.dotm`) becomes that of a
  document. A part in which nothing was put stays byte for byte.
- **Joining the pieces (3.1)**: a run of text is a `w:r` that holds one `w:t` beside a
  `w:rPr` and a `w:lastRenderedPageBreak` at most; a run with a tab, a break, a drawing or
  a field breaks a chain, and so does any element between two runs but a proofing mark
  (`w:proofErr`) and the start or end of a bookmark or of the text of a comment - Word leaves the
  bookmark `_GoBack` where the last edit was. Such a mark between the pieces goes behind the
  placeholder. Runs join only with siblings - not across a hyperlink.
  Only the text of the placeholder moves into the run of its start: what stands behind
  the placeholder in the last run stays there with its formatting. The text is moved as
  it is written, its references not resolved - a placeholder holds no character that
  needs one. A `w:t` that gets new text gets `xml:space="preserve"`. The prefix of
  WordprocessingML is the one the root of the part binds to its namespace (`w:` in every
  document Word writes); a fragment without the declaration is read with `w:`. The
  pieces are joined paragraph by paragraph (the outermost `w:p`, a text box with the
  paragraph around it), then once more over the part as a whole: a join reads the tags
  of what it works on anew, and reading the whole part for every placeholder took
  quadratic time (400 split placeholders: 47 s in the transpiled run, under 2 s now). A
  placeholder is `{`, optionally one of `# ? ! /`, a name of letters, digits, `_` and
  `-` that starts with a letter or `_`, optionally formats after colons (letters, digits,
  `_ - . :`), and `}`.
- **The reference tools (2.2)**: the validator is the set of XML schemas of ECMA-376
  itself, run by libxml2 through lxml, with the rules of Markup Compatibility applied in
  `docx-check.py` - the README asks for "validated against the schema of the format", and
  the schemas run on any runner without an SDK. A part whose root has no schema here
  (custom XML, the core properties, whose schema imports those of Dublin Core) is reported
  as not validated, not as an error. The schemas do not say which ids must be unique, so
  the script checks the ids of drawings (`wp:docPr`) and bookmarks itself - a document
  with such an id twice is one Word reports as damaged. Reading back: python-docx;
  converting: LibreOffice to PDF, judged by the PDF it writes (it ends with 0 when it
  cannot load a file).
- **The documents for the tools (2.1)**: one local test class `ltcl_output` per test
  include that writes documents, so that each class keeps its own; the script takes every
  one it finds. A document only loaded and rendered carries the document it came from,
  and the tools compare the text of both; a document a test built carries its expected
  text.
- **Test files (0.6)**: each hand-written document is a folder of XML parts, so a change
  is a readable diff; the `.docx` beside it is committed too, so that a person can open
  it. The script zips with deflate and a fixed time stamp; `--check` compares the
  inflated entries with the folder, not the bytes, so another zlib does not fail it. The
  documents reach the tests base64 encoded (`conv_decode_x_base64` of the context class).
- **Placeholder of task 0.1**: the facade itself, with a constant `product` (a constant
  called `name` does not transpile - it clashes with the `name` of a JavaScript class).

## Where the identifiers come from

ECMA-376, 5th edition: Part 1 (2016), Part 2 (Open Packaging Conventions, 2021), Part 4
(Transitional Migration Features, 2016), as published by Ecma International. Word writes
the Transitional form; Part 1 names the Strict identifiers, Part 4 those of Transitional.

- **Content types stream** namespace `http://schemas.openxmlformats.org/package/2006/content-types`:
  Part 2, `opc-contentTypes.xsd`.
- **Relationships** namespace `http://schemas.openxmlformats.org/package/2006/relationships`
  and the content type `application/vnd.openxmlformats-package.relationships+xml`: Part 2,
  6.5.2.1.
- **Main document**: the content type
  `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml` - Part
  1, 11.3.10; the namespace `http://schemas.openxmlformats.org/wordprocessingml/2006/main`
  and the relationship type
  `http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument` -
  Part 4, 9.2.10 (Transitional).
- **Page size A4** of the test files (`w:pgSz w:w="11906" w:h="16838"`): 210 x 297 mm in
  twentieths of a point (Part 1, 17.6.13).
