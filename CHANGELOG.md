# Changelog

## 0.6.1

Fixes. A block inside a block that stands in one paragraph is expanded: `{#T}{A}{?B}, {/B}{/T}` and a repeat in a repeat of one paragraph left the inner markers in the document and listed them as missing. `{NAME:date}` of an empty text field is empty, as it is for an initial date: it was shown as the date of eight blanks (`00000000` in the tests). The reader no longer reads the tab stops of a paragraph (`w:pPr/w:tabs/w:tab`) as tab characters at the start of its text. The header row of a table without rows leaves out the components that are no values, as a table with rows does - it had a column for each of them. A table whose rows have no value to show (nothing but structures, tables or references) raises `DOCX_CREATE` instead of ending in a runtime error. Faster: the pieces of split placeholders are joined paragraph by paragraph, so a template with many of them no longer takes quadratic time.

Two tables added one after the other, with `table( )` or `sections( )`, stay two tables: Word showed them as one, as no paragraph stood between them.

Filling a template: a table whose rows stand in a content control is no longer removed as a table without rows. A cell whose last paragraph is followed by the end of a bookmark no longer gets an empty paragraph. `{NAME:date}` and `{NAME:time}` of a number field take its digits (`20261216`) as the date or the time: moved into a date, a number is a count of days. `{NAME:time}` of an empty text field is empty, as `{NAME:date}` is. Ids and bookmark names in a repeat stay unique also when a line feed stands before the attribute.

Creating a document: markup around `{PAGE}` and `{PAGES}` holds to its end (`<b>Page {PAGE} of {PAGES}</b>` was bold only up to the first field). A line feed in a title of a table is a line break, as is one at the end of a value; a carriage return alone is one everywhere. An initial entry of `widths` counts as no width, not as a column of 0 mm. A JPEG with fill bytes before a marker is read.

Reading: text a revision moved away is not read a second time, and tabs and breaks of deleted text are not read. A hyphen that does not break is read as a hyphen. A created or changed date with a fraction of a second no longer becomes a second 60. `set_properties( )` replaces a property it added before instead of adding it twice, and raises `DOCX_PROPERTIES` when the core properties are cut off.

`remove( )` of the package keeps a relationship whose id differs in upper and lower case only. `tools/controls.py` keeps blanks at the start and the end of a value and reads `--values` as UTF-8.

Filling a template with many blocks no longer takes quadratic time: each block is expanded within the paragraph, the row or the paragraphs it stands in, and tables without rows are removed together. With 400 blocks of paragraphs a run of the tests takes 1.7 seconds instead of 41, with 400 tables that hold two blocks each 2.6 instead of 218. The documents are the same. A bookmark that starts in a repeat and ends behind it is closed again: its end went to the second copy, and the first stayed open.

Templates that a filled document came out of wrong: a template saved as `.dotx` or `.dotm` gave a DOCX that said it is a template, which Word does not open. A content control bound to a document property or to custom XML showed the bound value again in place of the filled one; it is no longer bound when a placeholder in it is filled. A placeholder that a bookmark or a comment cuts in two (Word leaves the bookmark `_GoBack` where the last edit was) is filled. A picture of the kind SVG, one with an artistic effect and one linked to a file show the new image, not the old one; an image for a chart or a shape is listed as missing instead of being dropped. A section break in the paragraph of a marker stays. A block that is removed no longer takes one half of a bookmark with it. A content control that lost its last paragraph gets an empty one. A tab in a value is a tab of the document, in `fill( )` and in `create( )`.

New in templates: the markers of a block may stand in two rows of a table, which repeats these rows and those between them; `{TABLE_LINE}` is the row of a table whose rows are values. An image added without a size is no larger than the page between its margins. A Strict Open XML document raises an error that names it.

## 0.6.0

Append reusable sections with nested item tables and optionally prune unreferenced media.

## 0.5.0

Read, create and fill Word documents. The optional fill_strict method rejects unresolved placeholders. Existing fill behavior is unchanged.

This is the first tagged version. There is no earlier tagged API to migrate from.

## API and update policy

Start with zabapdoc_cl_adoc_docx. Public methods and types documented for these entry points and the objects they return are the supported integration surface. Context copies, test classes, demos and build scripts are internal.

Versions follow Semantic Versioning. During 0.x, incompatible API changes require a minor version bump and migration notes. Patches retain the documented API. From 1.0, incompatible changes require a major version bump. Pin a tag when installing with abapGit.

Install a release by its tag `vX.Y.Z`, or by `vX.Y.Z-702` for the matching generated 7.02 source. The build checks syntax and runs transpiled ABAP Unit tests. SAP system activation and runtime behavior are unverified.
