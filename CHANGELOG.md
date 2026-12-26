# Changelog

## 0.6.1

Fixes. A block inside a block that stands in one paragraph is expanded: `{#T}{A}{?B}, {/B}{/T}` and a repeat in a repeat of one paragraph left the inner markers in the document and listed them as missing. `{NAME:date}` of an empty text field is empty, as it is for an initial date: it was shown as the date of eight blanks (`00000000` in the tests). The reader no longer reads the tab stops of a paragraph (`w:pPr/w:tabs/w:tab`) as tab characters at the start of its text. The header row of a table without rows leaves out the components that are no values, as a table with rows does - it had a column for each of them. A table whose rows have no value to show (nothing but structures, tables or references) raises `DOCX_CREATE` instead of ending in a runtime error. Faster: the pieces of split placeholders are joined paragraph by paragraph, so a template with many of them no longer takes quadratic time.

Two tables added one after the other, with `table( )` or `sections( )`, stay two tables: Word showed them as one, as no paragraph stood between them.

## 0.6.0

Append reusable sections with nested item tables and optionally prune unreferenced media.

## 0.5.0

Read, create and fill Word documents. The optional fill_strict method rejects unresolved placeholders. Existing fill behavior is unchanged.

This is the first tagged version. There is no earlier tagged API to migrate from.

## API and update policy

Start with zabapdoc_cl_adoc_docx. Public methods and types documented for these entry points and the objects they return are the supported integration surface. Context copies, test classes, demos and build scripts are internal.

Versions follow Semantic Versioning. During 0.x, incompatible API changes require a minor version bump and migration notes. Patches retain the documented API. From 1.0, incompatible changes require a major version bump. Pin a tag when installing with abapGit.

Install a release by its tag `vX.Y.Z`, or by `vX.Y.Z-702` for the matching generated 7.02 source. The build checks syntax and runs transpiled ABAP Unit tests. SAP system activation and runtime behavior are unverified.
