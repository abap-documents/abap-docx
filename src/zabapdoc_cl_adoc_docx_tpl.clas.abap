"! <p class="shorttext synchronized">docx - fill a template</p>
"! A template is a document with placeholders; this class finds them in the
"! XML of its parts and puts the values in.
"!
"! Word splits the text of a paragraph into runs of equal formatting where
"! nobody expects it: a placeholder typed in one go is often stored in three
"! runs, because the spelling checker marked a part of it. join( ) puts the
"! pieces of a placeholder together into the run that holds its start, which
"! keeps its formatting. A paragraph that holds no placeholder in pieces is
"! left byte for byte as it is.
"!
"! fill( ) puts the values of the data into every placeholder {NAME} of the
"! main document, its headers, footers, footnotes and endnotes - text boxes
"! are part of these. The data is a structure, or an object with public
"! attributes; {CUSTOMER-NAME} is the component NAME of the component
"! CUSTOMER. A value is escaped for XML; a line break in it becomes a line
"! break of the document.
"!
"! After a colon a placeholder says how its value is shown to the user -
"! with the rules and the method of the context class the forms of
"! abap-pdf use (conv_get_text_by_user):
"!   {BSTDK:date}  {UZEIT:time}  {RATE:number}  {RATE:number:2}
"!   {NETWR:amount:WAERS}    the amount with the decimals and the code of
"!                           the currency in the component WAERS
"!   {MENGE:quantity:MEINS}  the quantity with the decimals and the unit
"!                           in the component MEINS
"! Instead of a component the currency or the unit may be written as it
"! is: {NETWR:amount:EUR}. A placeholder with a format this class does not
"! know, or with a value that is no date or time for date and time, stays
"! as it is written.
"!
"! A placeholder the data has no component for stays as it is; fill( )
"! raises nothing for it, and missing( ) lists it.
"!
"! {#T_ITEMS} ... {/T_ITEMS} repeats what is between them for every row of
"! the table T_ITEMS; inside, {FIELD} is a component of the row, and a name
"! the row does not have is looked up in the data around it. Both markers
"! in one paragraph: the text between them is repeated. Both in one table
"! row: the row is repeated and the markers go; in two rows of one table:
"! these rows and those between them are repeated. Otherwise the paragraphs
"! and tables between the two paragraphs that hold the markers are
"! repeated, and those two paragraphs go. An empty table leaves nothing; a
"! table that loses its last row goes as a whole, and a cell that loses
"! its last paragraph gets an empty one. In a table whose rows are values
"! and no structures, {TABLE_LINE} is the row.
"!
"! {?NAME} ... {/NAME} keeps what is between the markers when NAME is not
"! initial, {!NAME} ... {/NAME} when it is - a table is initial without
"! rows. The markers go; the shapes are those of a repeat.
"!
"! What a repeat copies must stay unique in the document all the same: the
"! id of a drawing (wp:docPr, ECMA-376 Part 1, 20.4.2.5), the id and the
"! name of a bookmark (17.13.6.2). A copy gets the next free id, and a
"! bookmark name its number behind an underscore (item_2).
"!
"! A picture whose alternative text is {NAME} is replaced by the image in
"! the component NAME, an xstring of a PNG or a JPEG: the bytes go in as a
"! new part with its relationship, the picture keeps its size in the
"! template, and its alternative text is emptied. An initial value removes
"! the picture. In a repeat, every row gets its own image.
"!
"! A content control that shows a value of the document properties or of
"! custom XML (w:dataBinding) is cut off from it when a placeholder stands
"! in it: Word would put the bound value back over the filled one. A
"! template (DOTX, DOTM) becomes a document.
"!
"! The class works on the text of the XML: it changes the document where a
"! placeholder is and keeps everything else as it came in - an element or an
"! attribute it does not know goes into the result unchanged.
CLASS zabapdoc_cl_adoc_docx_tpl DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.

    "! The namespace of WordprocessingML (ECMA-376 Part 4, 9.2.10, Transitional)
    CONSTANTS ns_main TYPE string VALUE `http://schemas.openxmlformats.org/wordprocessingml/2006/main`.

    CONSTANTS:
      "! The relationship types of the parts that hold text (ECMA-376 Part 4, 9.2, Transitional)
      BEGIN OF cs_rel,
        office_document TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`,
        header          TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/header`,
        footer          TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer`,
        footnotes       TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes`,
        endnotes        TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes`,
        "! ECMA-376 Part 4, 13.2.14
        image           TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`,
      END OF cs_rel.

    "! Fills a template.
    "! @parameter template | the document with the placeholders
    "! @parameter data     | a structure, or an object whose public attributes are the values
    "! @parameter result   | the filled template: document( ) is the result
    "! @raising zabapdoc_cx_adoc_docx_error | the template is no document of WordprocessingML
    CLASS-METHODS fill
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_tpl.

    "! The filled document.
    "! @parameter result | the DOCX
    METHODS document
      RETURNING
        VALUE(result) TYPE xstring.

    "! True when a package holds a document of the Strict form, which the classes
    "! do not read: its relationships and namespaces have other names.
    "! @parameter pkg    | the package
    "! @parameter result | abap_true when its main document is a Strict one
    CLASS-METHODS is_strict
      IMPORTING
        !pkg          TYPE REF TO zabapdoc_cl_adoc_docx_pkg
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! What was not replaced: every placeholder that stays in the document
    "! because the data has no value for it, once, as it is written
    "! ({UNKNOWN}, {TEXT:date}), in the order of the parts and of the text.
    "! @parameter result | the placeholders; empty when every one got its value
    METHODS missing
      RETURNING
        VALUE(result) TYPE string_table.

    "! The XML of a part with the pieces of every placeholder joined.
    "! Within a paragraph, neighbouring runs of text (separated by nothing or by
    "! proofing marks only) are joined where a placeholder starts in one and
    "! ends in another: the text of the placeholder moves into the run that
    "! holds its start, runs that become empty are removed, the proofing
    "! marks between the pieces are dropped. Runs that hold no part of such a
    "! placeholder are not touched.
    "! @parameter xml    | the XML of a part of WordprocessingML
    "! @parameter result | the XML with every placeholder in one run
    "! @raising zabapdoc_cx_adoc_docx_error | a tag of the XML is not closed
    CLASS-METHODS join
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! True when a text is a placeholder: in braces a name, optionally behind
    "! one of # ? ! / and followed by formats after colons - {NAME},
    "! {#T_ITEMS}, {/T_ITEMS}, {NETWR:amount:WAERS}.
    "! @parameter val    | the text with its braces
    "! @parameter result | abap_true when it is a placeholder
    CLASS-METHODS is_placeholder
      IMPORTING
        !val          TYPE string
      RETURNING
        VALUE(result) TYPE abap_bool.

  PROTECTED SECTION.

  PRIVATE SECTION.

    TYPES ty_t_index TYPE STANDARD TABLE OF i WITH DEFAULT KEY.

    "! The data a name is looked up in, the innermost last
    TYPES ty_t_context TYPE STANDARD TABLE OF REF TO data WITH DEFAULT KEY.

    DATA mv_document TYPE xstring.
    DATA mt_missing TYPE string_table.
    "! the package being filled, and the part being filled: images go in there
    DATA mo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA mv_part TYPE string.

    "! The XML with every picture of an alternative text {NAME} replaced by its image
    METHODS images
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string.

    "! The XML of a drawing with every picture in it showing the image of a
    "! relationship; empty when it has no picture. What the picture says about
    "! its old image - another form of it, a file it is linked to - goes
    CLASS-METHODS show_image
      IMPORTING
        !drawing      TYPE string
        !id           TYPE string
        !placeholder  TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The XML without some elements, given by the index of their nodes, in order
    CLASS-METHODS without
      IMPORTING
        !xml          TYPE string
        !nodes        TYPE ty_t_node
        !elements     TYPE ty_t_index
      RETURNING
        VALUE(result) TYPE string.

    "! The tag without an attribute
    CLASS-METHODS cut_attr
      IMPORTING
        !tag          TYPE string
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The XML with the content controls that hold a placeholder cut off from
    "! the value they are bound to, and no longer showing a prompt
    CLASS-METHODS unbind
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! True when a placeholder stands in the text
    CLASS-METHODS has_placeholder
      IMPORTING
        !text         TYPE string
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! An image put into the package as a new part of the part being filled:
    "! the id of its relationship; empty when the bytes are no PNG and no JPEG
    METHODS add_image
      IMPORTING
        !content      TYPE xstring
      RETURNING
        VALUE(result) TYPE string.

    "! The content type of an image by its first bytes: image/png, image/jpeg; empty for others
    CLASS-METHODS image_type
      IMPORTING
        !content      TYPE xstring
      RETURNING
        VALUE(result) TYPE string.

    "! Lists a placeholder that was not replaced, once
    METHODS report
      IMPORTING
        !placeholder TYPE string.

    TYPES:
      "! A marker of a repeat or a condition, or the end of one
      BEGIN OF ty_s_marker,
        "! as written: {#T_ITEMS}
        text     TYPE string,
        "! # ? ! or /
        kind     TYPE string,
        "! the name in upper case: T_ITEMS
        name     TYPE string,
        "! the offset of its { in the XML
        offset   TYPE i,
        "! the nodes of its w:t, its run, its paragraph and its table row; 0 where there is none
        t        TYPE i,
        run      TYPE i,
        p        TYPE i,
        tr       TYPE i,
        "! abap_true when its run is a run of text that holds the marker and nothing else
        alone    TYPE abap_bool,
        "! where the open tag of its w:t stands, and its length
        t_offset TYPE i,
        t_length TYPE i,
      END OF ty_s_marker,
      ty_t_marker TYPE STANDARD TABLE OF ty_s_marker WITH DEFAULT KEY.

    TYPES:
      "! A range of the XML: from its first character to behind its last
      BEGIN OF ty_s_range,
        from TYPE i,
        to   TYPE i,
      END OF ty_s_range,
      ty_t_range TYPE STANDARD TABLE OF ty_s_range WITH DEFAULT KEY.

    TYPES:
      "! The XML of a part
      BEGIN OF ty_s_part_xml,
        name TYPE string,
        xml  TYPE string,
      END OF ty_s_part_xml,
      ty_t_part_xml TYPE STANDARD TABLE OF ty_s_part_xml WITH DEFAULT KEY.

    "! The parts with every id that must be unique in the document made unique:
    "! the second drawing and bookmark of an id - and every one after it - get
    "! the next free one, a bookmark of a name used before gets a new name
    CLASS-METHODS renumber
      CHANGING
        !parts TYPE ty_t_part_xml.

    "! The XML without the halves of bookmarks a repeat has left alone: a bookmark
    "! that starts in a repeat and ends behind it has one end for the starts of
    "! all copies, and one that starts before it has an end in every copy. The
    "! first of them stays
    CLASS-METHODS pair_bookmarks
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The tag with the value of an attribute replaced; unchanged when it has none
    CLASS-METHODS set_attr
      IMPORTING
        !tag          TYPE string
        !name         TYPE string
        !value        TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A part filled: its placeholders joined, then the values put in
    METHODS part
      IMPORTING
        !xml          TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string.

    "! A piece of XML filled: its repeats and conditions expanded, the values put in
    METHODS process
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string.

    "! The parts of the XML the blocks stand in, in order and without overlap: the
    "! paragraph or the row of both markers, or everything from the paragraph of the
    "! one to that of the other. No block reaches out of them, so each is expanded
    "! on its own, without reading the rest of the document again
    CLASS-METHODS block_ranges
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE ty_t_range.

    "! The end of a block: the next end of its name that closes no block of that
    "! name between; initial when there is none
    CLASS-METHODS end_marker
      IMPORTING
        !markers      TYPE ty_t_marker
        !start        TYPE i
      RETURNING
        VALUE(result) TYPE ty_s_marker.

    "! The blocks of a piece of XML expanded in place, from the front; done has
    "! what they became, which is filled already
    METHODS expand
      IMPORTING
        !xml      TYPE string
        !prefix   TYPE string
        !contexts TYPE ty_t_context
      EXPORTING
        !result   TYPE string
        !done     TYPE ty_t_range.

    "! What must stay of a piece of XML that goes: the section break of a
    "! paragraph, and the halves of bookmarks whose other half stands elsewhere
    "! @parameter xml      | the XML
    "! @parameter from     | where the piece starts
    "! @parameter content  | where the content between the markers starts in it
    "! @parameter to       | the end of the piece
    "! @parameter kept     | what it became
    "! @parameter nodes    | the nodes of the XML
    "! @parameter ps       | the paragraphs of the markers when they go; initial when they stay
    "! @parameter before   | what must stay before what the piece became
    "! @parameter behind   | what must stay behind it
    CLASS-METHODS left_over
      IMPORTING
        !xml     TYPE string
        !from    TYPE i
        !content TYPE i
        !to      TYPE i
        !kept    TYPE string
        !prefix  TYPE string
        !nodes   TYPE ty_t_node OPTIONAL
        !ps      TYPE ty_t_index OPTIONAL
      EXPORTING
        !before  TYPE string
        !behind  TYPE string.

    "! A paragraph that holds nothing but the section break of another; empty when it has none
    CLASS-METHODS section_break
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !nodes        TYPE ty_t_node
        !p            TYPE i
      RETURNING
        VALUE(result) TYPE string.

    "! The content between the markers, once for every row of the table
    METHODS repeat_rows
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !contexts     TYPE ty_t_context
        !table        TYPE REF TO data
      RETURNING
        VALUE(result) TYPE string.

    "! The data at a path, the innermost data first; not bound when no data has it
    CLASS-METHODS lookup
      IMPORTING
        !path         TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE REF TO data.

    "! The markers of repeats and conditions in the text of the w:t of the XML
    CLASS-METHODS markers
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !nodes        TYPE ty_t_node
      RETURNING
        VALUE(result) TYPE ty_t_marker.

    "! The XML with the marker in a run of its own: the run that holds it is
    "! split into the run before it, the run of the marker and the run after it
    CLASS-METHODS isolate
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !nodes        TYPE ty_t_node
        !marker       TYPE ty_s_marker
      RETURNING
        VALUE(result) TYPE string.

    "! The XML without the text of the markers in their w:t
    CLASS-METHODS cut_markers
      IMPORTING
        !xml          TYPE string
        !offset       TYPE i
        !markers      TYPE ty_t_marker
      RETURNING
        VALUE(result) TYPE string.

    "! The XML made valid where content went: a table without a row goes, a
    "! cell that does not end with a paragraph and a header, footer, note or
    "! text box without one gets an empty paragraph
    CLASS-METHODS tidy
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The XML with the values of the placeholders in the text of every w:t
    METHODS values
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string.

    "! The text of a w:t with its placeholders replaced; changed tells whether one was
    METHODS text_values
      IMPORTING
        !text     TYPE string
        !prefix   TYPE string
        !contexts TYPE ty_t_context
      EXPORTING
        !result   TYPE string
        !changed  TYPE abap_bool.

    "! The value of a placeholder as text: NAME, NAME:format, NAME:format:option
    METHODS value
      IMPORTING
        !name     TYPE string
        !contexts TYPE ty_t_context
      EXPORTING
        !text     TYPE string
        !found    TYPE abap_bool.

    "! The value of the option of a format: the text of the component it
    "! names (WAERS), else the option as it is written (EUR)
    METHODS option_value
      IMPORTING
        !option       TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string.

    "! True when the value is a number of exactly len digits
    CLASS-METHODS is_digits
      IMPORTING
        !val          TYPE any
        !len          TYPE i
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! The component at a path of the data: CUSTOMER-NAME; not bound when there is none
    CLASS-METHODS component
      IMPORTING
        !data         TYPE any
        !path         TYPE string
      RETURNING
        VALUE(result) TYPE REF TO data.

    "! A component of a structure, or a public attribute of an object
    CLASS-METHODS component_of
      IMPORTING
        !node         TYPE any
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE REF TO data.

    "! A text as the text of a w:t: escaped, a line break as a w:br, a tab as a w:tab
    CLASS-METHODS as_text
      IMPORTING
        !val          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE string.

    TYPES ty_s_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node.
    TYPES ty_t_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.

    TYPES:
      "! A run of text: an element w:r of one w:t, beside a run properties and
      "! a rendered page break at most
      BEGIN OF ty_s_text_run,
        "! the node of the run
        run     TYPE i,
        "! the nodes of its w:t and of the close tag of the w:t
        t_open  TYPE i,
        t_close TYPE i,
        "! the text of the w:t as written (references not resolved)
        text    TYPE string,
      END OF ty_s_text_run,
      ty_t_text_run TYPE STANDARD TABLE OF ty_s_text_run WITH DEFAULT KEY.

    "! The tags of an XML text with their matches and parents.
    "! A close tag without its open tag (a fragment) has no match.
    CLASS-METHODS nodes
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE ty_t_node.

    "! The prefix bound to the namespace of WordprocessingML, with its colon: w:
    CLASS-METHODS prefix
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The XML with the pieces of one placeholder joined; unchanged when there is none to join
    CLASS-METHODS join_one
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! True for a mark of a place in the text: the start or the end of a bookmark
    "! or of the text of a comment. It stands between two runs and is no text
    CLASS-METHODS is_mark
      IMPORTING
        !node         TYPE ty_s_node
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! The marks of places between two nodes
    CLASS-METHODS marks
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !nodes        TYPE ty_t_node
        !first        TYPE i
        !last         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    "! The run as a run of text, when it is one
    CLASS-METHODS text_run
      IMPORTING
        !xml     TYPE string
        !nodes   TYPE ty_t_node
        !run     TYPE i
        !prefix  TYPE string
      EXPORTING
        !result  TYPE ty_s_text_run
        !is_text TYPE abap_bool.

    "! The open tag of a w:t with xml:space="preserve"
    CLASS-METHODS preserve
      IMPORTING
        !tag          TYPE string
      RETURNING
        VALUE(result) TYPE string.

ENDCLASS.


CLASS zabapdoc_cl_adoc_docx_tpl IMPLEMENTATION.

  METHOD fill.

    DATA lv_main TYPE string.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp56 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF temp56.
      DATA temp57 TYPE string.
    DATA temp58 TYPE string_table.
    DATA lt_part LIKE temp58.
    DATA temp60 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
      DATA temp61 LIKE sy-subrc.
    DATA temp62 TYPE REF TO data.
DATA temp65 TYPE ty_t_context.
DATA lt_context LIKE temp65.
    DATA temp63 TYPE ty_t_part_xml.
    DATA lt_filled LIKE temp63.
    DATA lv_part LIKE LINE OF lt_part.
      DATA temp64 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_part_xml.
    DATA ls_filled LIKE LINE OF lt_filled.
    DATA lv_types TYPE string.
    DATA lv_as_document TYPE string.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( template ).
    temp56 = lo_pkg->rels( ).
    LOOP AT temp56 INTO ls_rel WHERE type = cs_rel-office_document AND external = abap_false.
      lv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF lv_main IS INITIAL OR lo_pkg->has( lv_main ) = abap_false.
      IF is_strict( lo_pkg ) = abap_true.
        temp57 = `DOCX_TEMPLATE - a Strict Open XML document: save it as a Word document (*.docx)`.
      ELSE.
        temp57 = `DOCX_TEMPLATE - the package has no main document`.
      ENDIF.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = temp57.
    ENDIF.

    " the main document and the parts of its text: headers, footers, notes
    CLEAR temp58.
    INSERT lv_main INTO TABLE temp58.
    lt_part = temp58.
    temp60 = lo_pkg->rels( lv_main ).
    LOOP AT temp60 INTO ls_rel
         WHERE external = abap_false
           AND ( type = cs_rel-header OR type = cs_rel-footer OR type = cs_rel-footnotes OR type = cs_rel-endnotes ).
      READ TABLE lt_part WITH KEY table_line = ls_rel-part TRANSPORTING NO FIELDS.
      temp61 = sy-subrc.
      IF lo_pkg->has( ls_rel-part ) = abap_true AND NOT temp61 = 0.
        INSERT ls_rel-part INTO TABLE lt_part.
      ENDIF.
    ENDLOOP.

    CREATE OBJECT result.
    result->mo_pkg = lo_pkg.
GET REFERENCE OF data INTO temp62.
CLEAR temp65.
INSERT temp62 INTO TABLE temp65.
lt_context = temp65.
    CLEAR temp63.
    lt_filled = temp63.
    LOOP AT lt_part INTO lv_part.
      result->mv_part = lv_part.
      CLEAR temp64.
      temp64-name = lv_part.
      temp64-xml = result->part( xml = lo_pkg->get_text( lv_part ) contexts = lt_context ).
      INSERT temp64 INTO TABLE lt_filled.
    ENDLOOP.
    renumber( CHANGING parts = lt_filled ).
    LOOP AT lt_filled INTO ls_filled.
      IF ls_filled-xml <> lo_pkg->get_text( ls_filled-name ).
        lo_pkg->set_text( name = ls_filled-name
                          text = ls_filled-xml ).
      ENDIF.
    ENDLOOP.
    " a template filled is a document: Word opens no DOCX that says it is a template
    lv_types = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types ).
    lv_as_document = replace( val  = lv_types
                                    sub  = `.wordprocessingml.template.main+xml`
                                    with = `.wordprocessingml.document.main+xml` ).
    lv_as_document = replace( val  = lv_as_document
                              sub  = `.ms-word.template.macroEnabledTemplate.main+xml`
                              with = `.ms-word.document.macroEnabled.main+xml` ).
    IF lv_as_document <> lv_types.
      lo_pkg->set_text( name = zabapdoc_cl_adoc_docx_pkg=>content_types
                        text = lv_as_document ).
    ENDIF.
    result->mv_document = lo_pkg->render( ).

  ENDMETHOD.

  METHOD is_strict.

    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA temp65 LIKE sy-subrc.
    DATA temp1 TYPE xsdboolean.
    lt_rel = pkg->rels( ).
    READ TABLE lt_rel WITH KEY type = `http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument` TRANSPORTING NO FIELDS.
    temp65 = sy-subrc.
    temp1 = boolc( temp65 = 0 ).
    result = temp1.

  ENDMETHOD.

  METHOD document.

    result = mv_document.

  ENDMETHOD.

  METHOD missing.

    result = mt_missing.

  ENDMETHOD.

  METHOD report.

    DATA temp66 LIKE sy-subrc.
    READ TABLE mt_missing WITH KEY table_line = placeholder TRANSPORTING NO FIELDS.
    temp66 = sy-subrc.
    IF NOT temp66 = 0.
      INSERT placeholder INTO TABLE mt_missing.
    ENDIF.

  ENDMETHOD.

  METHOD part.

    DATA lv_prefix TYPE string.
    DATA lv_joined TYPE string.
    DATA lv_unbound TYPE string.
    lv_prefix = prefix( xml ).
    lv_joined = join( xml ).
    lv_unbound = unbind( xml    = lv_joined
                               prefix = lv_prefix ).
    result = process( xml      = lv_unbound
                      prefix   = lv_prefix
                      contexts = contexts ).
    IF result = lv_unbound.
      " nothing was filled: the content controls stay as they are
      result = lv_joined.
    ENDIF.
    IF result <> xml.
      result = tidy( xml    = result
                     prefix = lv_prefix ).
    ENDIF.

  ENDMETHOD.

  METHOD renumber.

    TYPES:
      BEGIN OF ty_s_pending,
        old TYPE string,
        new TYPE string,
      END OF ty_s_pending.

    DATA lt_drawing  TYPE string_table.
    DATA lt_id       TYPE string_table.
    DATA lt_name     TYPE string_table.
    TYPES temp1 TYPE STANDARD TABLE OF ty_s_pending WITH DEFAULT KEY.
DATA lt_pending  TYPE temp1.
    DATA lv_max_draw TYPE i.
    DATA lv_max_id   TYPE i.
    DATA lv_number   TYPE i.
    DATA lv_value    TYPE string.
    DATA lv_from     TYPE i.

    " the highest ids in use
    DATA ls_part LIKE LINE OF parts.
      DATA lv_prefix TYPE string.
      DATA temp67 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
      DATA ls_tag LIKE LINE OF temp67.
        DATA lv_tag TYPE string.
    FIELD-SYMBOLS <part> LIKE LINE OF parts.
      DATA lv_result TYPE string.
      DATA temp68 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
        DATA lv_new LIKE lv_tag.
          DATA temp69 LIKE sy-subrc.
          DATA temp70 LIKE sy-tabix.
          DATA temp71 LIKE sy-subrc.
          DATA temp72 LIKE sy-tabix.
            DATA temp73 TYPE ty_s_pending.
          DATA lv_name TYPE string.
          DATA temp74 TYPE string.
          DATA temp76 LIKE sy-subrc.
          DATA temp77 LIKE sy-subrc.
          DATA temp78 LIKE sy-tabix.
              DATA lv_suffix TYPE string.
              DATA lv_base LIKE lv_name.
              DATA temp75 TYPE string.
              DATA temp79 LIKE sy-subrc.
              DATA temp80 LIKE sy-subrc.
              DATA temp81 LIKE sy-tabix.
          DATA temp2 TYPE string.
          DATA ls_pending LIKE LINE OF lt_pending.
            DATA lv_pending LIKE sy-tabix.
    LOOP AT parts INTO ls_part.
      lv_prefix = prefix( ls_part-xml ).
      temp67 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( ls_part-xml ).
      LOOP AT temp67 INTO ls_tag
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_tag = substring( val = ls_part-xml
                                  off = ls_tag-offset
                                  len = ls_tag-length ).
        IF ls_tag-name = `docPr` OR ls_tag-name CP `*:docPr`.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = `id` ).
          IF lv_value CO `0123456789` AND strlen( lv_value ) BETWEEN 1 AND 9.
            lv_number = lv_value.
            lv_max_draw = nmax( val1 = lv_max_draw
                                val2 = lv_number ).
          ENDIF.
        ELSEIF ls_tag-name = |{ lv_prefix }bookmarkStart|.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = |{ lv_prefix }id| ).
          IF lv_value CO `0123456789` AND strlen( lv_value ) BETWEEN 1 AND 9.
            lv_number = lv_value.
            lv_max_id = nmax( val1 = lv_max_id
                              val2 = lv_number ).
          ENDIF.
        ENDIF.
      ENDLOOP.
    ENDLOOP.

    " in the order of the parts and their text: the first keeps its id
    LOOP AT parts ASSIGNING <part>.
      CLEAR lt_pending.
      lv_prefix = prefix( <part>-xml ).
      <part>-xml = pair_bookmarks( xml    = <part>-xml
                                   prefix = lv_prefix ).
      lv_result = ``.
      lv_from = 0.
      temp68 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( <part>-xml ).
      LOOP AT temp68 INTO ls_tag
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_tag = substring( val = <part>-xml
                            off = ls_tag-offset
                            len = ls_tag-length ).
        lv_new = lv_tag.
        IF ls_tag-name = `docPr` OR ls_tag-name CP `*:docPr`.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = `id` ).
          temp70 = sy-tabix.
          READ TABLE lt_drawing WITH KEY table_line = lv_value TRANSPORTING NO FIELDS.
          temp69 = sy-subrc.
          sy-tabix = temp70.
          IF temp69 = 0.
            lv_max_draw = lv_max_draw + 1.
            lv_value = |{ lv_max_draw }|.
            lv_new = set_attr( tag   = lv_tag
                               name  = `id`
                               value = lv_value ).
          ENDIF.
          INSERT lv_value INTO TABLE lt_drawing.

        ELSEIF ls_tag-name = |{ lv_prefix }bookmarkStart|.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = |{ lv_prefix }id| ).
          temp72 = sy-tabix.
          READ TABLE lt_id WITH KEY table_line = lv_value TRANSPORTING NO FIELDS.
          temp71 = sy-subrc.
          sy-tabix = temp72.
          IF temp71 = 0.
            lv_max_id = lv_max_id + 1.
            " its end follows with the old id
            CLEAR temp73.
            temp73-old = lv_value.
            temp73-new = |{ lv_max_id }|.
            INSERT temp73 INTO TABLE lt_pending.
            lv_value = |{ lv_max_id }|.
            lv_new = set_attr( tag   = lv_new
                               name  = |{ lv_prefix }id|
                               value = lv_value ).
          ENDIF.
          INSERT lv_value INTO TABLE lt_id.
          lv_name = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                               name = |{ lv_prefix }name| ).
          temp74 = to_lower( lv_name ).
          IF lv_name IS NOT INITIAL.
            temp77 = sy-subrc.
            temp78 = sy-tabix.
            READ TABLE lt_name WITH KEY table_line = temp74 TRANSPORTING NO FIELDS.
            temp76 = sy-subrc.
            sy-subrc = temp77.
            sy-tabix = temp78.
          ENDIF.
          IF lv_name IS NOT INITIAL AND temp76 = 0.
            " the number at its end, the name cut to the 40 characters Word takes
            lv_number = 1.
            DO.
              lv_number = lv_number + 1.
              lv_suffix = |_{ lv_number }|.
              lv_base = lv_name.
              IF strlen( lv_base ) + strlen( lv_suffix ) > 40.
                lv_base = substring( val = lv_base
                                     len = 40 - strlen( lv_suffix ) ).
              ENDIF.
              temp75 = to_lower( lv_base && lv_suffix ).
              temp80 = sy-subrc.
              temp81 = sy-tabix.
              READ TABLE lt_name WITH KEY table_line = temp75 TRANSPORTING NO FIELDS.
              temp79 = sy-subrc.
              sy-subrc = temp80.
              sy-tabix = temp81.
              IF NOT temp79 = 0.
                EXIT.
              ENDIF.
            ENDDO.
            lv_name = lv_base && lv_suffix.
            lv_new = set_attr( tag   = lv_new
                               name  = |{ lv_prefix }name|
                               value = zabapdoc_cl_adoc_docx_context=>c_escape_xml( lv_name ) ).
          ENDIF.
          temp2 = to_lower( lv_name ).
          INSERT temp2 INTO TABLE lt_name.

        ELSEIF ls_tag-name = |{ lv_prefix }bookmarkEnd|.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = |{ lv_prefix }id| ).
          LOOP AT lt_pending INTO ls_pending WHERE old = lv_value.
            lv_pending = sy-tabix.
            lv_new = set_attr( tag   = lv_tag
                               name  = |{ lv_prefix }id|
                               value = ls_pending-new ).
            DELETE lt_pending INDEX lv_pending.
            EXIT.
          ENDLOOP.
        ENDIF.

        IF lv_new <> lv_tag.
          lv_result = lv_result && substring( val = <part>-xml
                                              off = lv_from
                                              len = ls_tag-offset - lv_from ) && lv_new.
          lv_from = ls_tag-offset + ls_tag-length.
        ENDIF.
      ENDLOOP.
      IF lv_from > 0.
        <part>-xml = lv_result && substring( val = <part>-xml
                                             off = lv_from ).
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD pair_bookmarks.

    TYPES:
      BEGIN OF ty_s_mark,
        id     TYPE string,
        start  TYPE abap_bool,
        offset TYPE i,
        length TYPE i,
      END OF ty_s_mark.
    TYPES:
      BEGIN OF ty_s_use,
        id     TYPE string,
        " the ends still to come, and the bookmarks open
        ends   TYPE i,
        open   TYPE i,
        closed TYPE abap_bool,
      END OF ty_s_use.

    TYPES temp2 TYPE STANDARD TABLE OF ty_s_mark WITH DEFAULT KEY.
DATA lt_mark TYPE temp2.
    TYPES temp3 TYPE STANDARD TABLE OF ty_s_use WITH DEFAULT KEY.
DATA lt_use  TYPE temp3.
    DATA lv_from TYPE i.
    DATA lv_drop TYPE abap_bool.

    FIELD-SYMBOLS <use> TYPE ty_s_use.

    DATA temp76 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp76.
      DATA temp77 TYPE ty_s_mark.
      DATA temp4 TYPE xsdboolean.
      DATA ls_mark LIKE temp77.
      DATA temp78 LIKE sy-subrc.
        DATA temp79 TYPE ty_s_use.
        DATA temp5 TYPE xsdboolean.
        DATA temp6 TYPE xsdboolean.
    temp76 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( xml ).
    LOOP AT temp76 INTO ls_tag
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
           AND ( name = |{ prefix }bookmarkStart| OR name = |{ prefix }bookmarkEnd| ).
      CLEAR temp77.
      temp77-id = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag = substring( val = xml off = ls_tag-offset len = ls_tag-length ) name = |{ prefix }id| ).
      temp4 = boolc( ls_tag-name = |{ prefix }bookmarkStart| ).
      temp77-start = temp4.
      temp77-offset = ls_tag-offset.
      temp77-length = ls_tag-length.
      ls_mark = temp77.
      INSERT ls_mark INTO TABLE lt_mark.
      READ TABLE lt_use WITH KEY id = ls_mark-id TRANSPORTING NO FIELDS.
      temp78 = sy-subrc.
      IF NOT temp78 = 0.
        CLEAR temp79.
        temp79-id = ls_mark-id.
        INSERT temp79 INTO TABLE lt_use.
      ENDIF.
      IF ls_mark-start = abap_false.
        READ TABLE lt_use WITH KEY id = ls_mark-id ASSIGNING <use>.
        <use>-ends = <use>-ends + 1.
      ENDIF.
    ENDLOOP.

    LOOP AT lt_mark INTO ls_mark.
      READ TABLE lt_use WITH KEY id = ls_mark-id ASSIGNING <use>.
      IF ls_mark-start = abap_true.
        " no end is left for it
        temp5 = boolc( <use>-open > 0 AND <use>-ends <= <use>-open ).
        lv_drop = temp5.
        IF lv_drop = abap_false.
          <use>-open = <use>-open + 1.
        ENDIF.
      ELSE.
        " its bookmark is closed already
        temp6 = boolc( <use>-open = 0 AND <use>-closed = abap_true ).
        lv_drop = temp6.
        <use>-ends = <use>-ends - 1.
        IF <use>-open > 0.
          <use>-open = <use>-open - 1.
          <use>-closed = abap_true.
        ENDIF.
      ENDIF.
      IF lv_drop = abap_true.
        result = result && substring( val = xml
                                      off = lv_from
                                      len = ls_mark-offset - lv_from ).
        lv_from = ls_mark-offset + ls_mark-length.
      ENDIF.
    ENDLOOP.
    result = result && substring( val = xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD set_attr.
    DATA lv_tag TYPE string.
    DATA temp82 TYPE string_table.
    DATA temp80 LIKE temp82.
    DATA lv_quote LIKE LINE OF temp80.
      DATA lv_at TYPE i.
      DATA lv_start TYPE i.
      DATA lv_end TYPE i.

    result = tag.
    " any white space may stand before the name: a line feed in indented XML
    lv_tag = translate( val  = tag
                              from = |\t\r\n|
                              to   = `   ` ).
    CLEAR temp82.
    INSERT `"` INTO TABLE temp82.
    INSERT `'` INTO TABLE temp82.
    temp80 = temp82.
    LOOP AT temp80 INTO lv_quote.
      lv_at = find( val = lv_tag
                          sub = | { name }={ lv_quote }| ).
      IF lv_at < 0.
        CONTINUE.
      ENDIF.
      lv_start = lv_at + strlen( name ) + 3.
      lv_end = find( val = tag
                           sub = lv_quote
                           off = lv_start ).
      IF lv_end < 0.
        RETURN.
      ENDIF.
      result = substring( val = tag
                          len = lv_start ) && value && substring( val = tag
                                                                  off = lv_end ).
      RETURN.
    ENDLOOP.

  ENDMETHOD.

  METHOD lookup.

    FIELD-SYMBOLS <node> TYPE any.

    " the innermost data first
    DATA lv_index TYPE i.
      DATA lr_context LIKE LINE OF contexts.
      FIELD-SYMBOLS <temp84> LIKE LINE OF contexts.
      DATA temp85 LIKE sy-tabix.
    lv_index = lines( contexts ).
    WHILE lv_index > 0.
      " in two steps: the downport makes READ TABLE ... ASSIGNING of
      " ASSIGN table[ i ]->*, which assigns the reference, not the data
      temp85 = sy-tabix.
      READ TABLE contexts INDEX lv_index ASSIGNING <temp84>.
      sy-tabix = temp85.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      lr_context = <temp84>.
      ASSIGN lr_context->* TO <node>.
      result = component( data = <node>
                          path = path ).
      IF result IS BOUND.
        RETURN.
      ENDIF.
      lv_index = lv_index - 1.
    ENDWHILE.

  ENDMETHOD.

  METHOD process.

    DATA lv_at       TYPE i.
    DATA lv_xml      TYPE string.
    DATA lv_expanded TYPE string.
    DATA lt_expanded TYPE ty_t_range.
    DATA lt_done     TYPE ty_t_range.

    " the blocks; what they became is filled already and is left out when the
    " values are put in
    DATA temp81 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_range.
    DATA ls_range LIKE LINE OF temp81.
      DATA lv_shift TYPE i.
      DATA ls_done LIKE LINE OF lt_expanded.
        DATA temp82 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.
    temp81 = block_ranges( xml = xml prefix = prefix ).
    LOOP AT temp81 INTO ls_range.
      expand( EXPORTING xml      = substring( val = xml
                                              off = ls_range-from
                                              len = ls_range-to - ls_range-from )
                        prefix   = prefix
                        contexts = contexts
              IMPORTING result   = lv_expanded
                        done     = lt_expanded ).
      lv_xml = lv_xml && substring( val = xml
                                    off = lv_at
                                    len = ls_range-from - lv_at ).
      lv_shift = strlen( lv_xml ).
      LOOP AT lt_expanded INTO ls_done.
        CLEAR temp82.
        temp82-from = ls_done-from + lv_shift.
        temp82-to = ls_done-to + lv_shift.
        INSERT temp82 INTO TABLE lt_done.
      ENDLOOP.
      lv_xml = lv_xml && lv_expanded.
      lv_at = ls_range-to.
    ENDLOOP.
    lv_xml = lv_xml && substring( val = xml
                                  off = lv_at ).

    " the values, between the blocks
    lv_at = 0.
    LOOP AT lt_done INTO ls_done.
      result = result && values( xml      = substring( val = lv_xml
                                                       off = lv_at
                                                       len = ls_done-from - lv_at )
                                 prefix   = prefix
                                 contexts = contexts )
                      && substring( val = lv_xml
                                    off = ls_done-from
                                    len = ls_done-to - ls_done-from ).
      lv_at = ls_done-to.
    ENDLOOP.
    result = result && values( xml      = substring( val = lv_xml
                                                     off = lv_at )
                               prefix   = prefix
                               contexts = contexts ).

  ENDMETHOD.

  METHOD block_ranges.

    DATA ls_range TYPE ty_s_range.
    DATA lt_range TYPE ty_t_range.
    DATA lv_first TYPE i.
    DATA lv_last  TYPE i.

    DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
    DATA lt_marker TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_marker.
    DATA ls_start LIKE LINE OF lt_marker.
      DATA ls_end TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker.
      FIELD-SYMBOLS <temp83> LIKE LINE OF lt_node.
      DATA temp84 LIKE sy-tabix.
      FIELD-SYMBOLS <temp86> LIKE LINE OF lt_node.
      DATA temp88 LIKE sy-tabix.
      FIELD-SYMBOLS <temp85> LIKE LINE OF lt_node.
      DATA temp86 LIKE sy-tabix.
      FIELD-SYMBOLS <temp89> LIKE LINE OF lt_node.
      DATA temp90 LIKE sy-tabix.
      FIELD-SYMBOLS <temp11> LIKE LINE OF lt_node.
      DATA temp12 LIKE sy-tabix.
      FIELD-SYMBOLS <temp1> LIKE LINE OF lt_node.
      DATA temp2 LIKE sy-tabix.
      DATA ls_close LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp91> LIKE LINE OF lt_node.
      DATA temp92 LIKE sy-tabix.
      FIELD-SYMBOLS <temp13> LIKE LINE OF lt_node.
      DATA temp14 LIKE sy-tabix.
      DATA temp87 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.
      FIELD-SYMBOLS <temp93> LIKE LINE OF lt_node.
      DATA temp94 LIKE sy-tabix.
    DATA ls_next LIKE LINE OF lt_range.
    lt_node = nodes( xml ).
    lt_marker = markers( xml    = xml
                               prefix = prefix
                               nodes  = lt_node ).
    LOOP AT lt_marker INTO ls_start WHERE kind <> `/`.
      ls_end = end_marker( markers = lt_marker
                                 start   = sy-tabix ).
      IF ls_end IS INITIAL.
        CONTINUE.
      ENDIF.
      " the shapes of expand( ), in its order
      IF ls_start-p = ls_end-p AND ls_start-p <> 0.
        lv_first = ls_start-p.
        lv_last = ls_start-p.
      ELSEIF ls_start-p = ls_end-p AND ls_start-run <> 0 AND ls_end-run <> 0.
        lv_first = ls_start-run.
        lv_last = ls_end-run.
      ELSEIF ls_start-tr <> 0 AND ls_start-tr = ls_end-tr.
        lv_first = ls_start-tr.
        lv_last = ls_start-tr.
      ELSEIF ls_start-p <> 0 AND ls_end-p <> 0.
        lv_first = ls_start-p.
        lv_last = ls_end-p.
      ELSE.
        CONTINUE.
      ENDIF.
      temp84 = sy-tabix.
      READ TABLE lt_node INDEX lv_first ASSIGNING <temp83>.
      sy-tabix = temp84.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      temp88 = sy-tabix.
      READ TABLE lt_node INDEX lv_last ASSIGNING <temp86>.
      sy-tabix = temp88.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      IF <temp83>-parent <> <temp86>-parent AND ls_start-tr <> 0 AND ls_end-tr <> 0.
        lv_first = ls_start-tr.
        lv_last = ls_end-tr.
      ENDIF.
      " markers with different parents enclose no block
      temp86 = sy-tabix.
      READ TABLE lt_node INDEX lv_first ASSIGNING <temp85>.
      sy-tabix = temp86.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      temp90 = sy-tabix.
      READ TABLE lt_node INDEX lv_last ASSIGNING <temp89>.
      sy-tabix = temp90.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      IF NOT ( <temp85>-parent <> <temp89>-parent ).
        temp12 = sy-tabix.
        READ TABLE lt_node INDEX lv_first ASSIGNING <temp11>.
        sy-tabix = temp12.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF NOT ( <temp85>-parent <> <temp89>-parent ) AND NOT ( <temp11>-match = 0 ).
        temp2 = sy-tabix.
        READ TABLE lt_node INDEX lv_last ASSIGNING <temp1>.
        sy-tabix = temp2.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF <temp85>-parent <> <temp89>-parent
          OR <temp11>-match = 0 OR <temp1>-match = 0.
        CONTINUE.
      ENDIF.
      temp92 = sy-tabix.
      temp14 = sy-tabix.
      READ TABLE lt_node INDEX lv_last ASSIGNING <temp13>.
      sy-tabix = temp14.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      READ TABLE lt_node INDEX <temp13>-match ASSIGNING <temp91>.
      sy-tabix = temp92.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_close = <temp91>.
      CLEAR temp87.
      temp94 = sy-tabix.
      READ TABLE lt_node INDEX lv_first ASSIGNING <temp93>.
      sy-tabix = temp94.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      temp87-from = <temp93>-offset.
      temp87-to = ls_close-offset + ls_close-length.
      INSERT temp87 INTO TABLE lt_range.
    ENDLOOP.

    " those that overlap are one: a block in a row that is a block itself
    SORT lt_range BY from.
    LOOP AT lt_range INTO ls_next.
      IF ls_next-from < ls_range-to.
        ls_range-to = nmax( val1 = ls_range-to
                            val2 = ls_next-to ).
        CONTINUE.
      ENDIF.
      IF ls_range-to > 0.
        INSERT ls_range INTO TABLE result.
      ENDIF.
      ls_range = ls_next.
    ENDLOOP.
    IF ls_range-to > 0.
      INSERT ls_range INTO TABLE result.
    ENDIF.

  ENDMETHOD.

  METHOD end_marker.

    DATA lv_depth TYPE i.

    DATA lv_name TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-name.
    FIELD-SYMBOLS <temp95> LIKE LINE OF markers.
    DATA temp96 LIKE sy-tabix.
    DATA ls_marker LIKE LINE OF markers.
    temp96 = sy-tabix.
    READ TABLE markers INDEX start ASSIGNING <temp95>.
    sy-tabix = temp96.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    lv_name = <temp95>-name.
    LOOP AT markers INTO ls_marker FROM start + 1 WHERE name = lv_name.
      IF ls_marker-kind <> `/`.
        lv_depth = lv_depth + 1.
      ELSEIF lv_depth > 0.
        lv_depth = lv_depth - 1.
      ELSE.
        result = ls_marker.
        RETURN.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD expand.

    DATA lv_from     TYPE i.
    DATA lv_region   TYPE i.
    DATA lv_to       TYPE i.
    DATA lv_inner    TYPE string.
    DATA lv_expanded TYPE string.
    DATA lt_done     TYPE ty_t_range.
    DATA lt_kept     TYPE ty_t_range.
    DATA lv_content  TYPE i.
    DATA lt_p        TYPE ty_t_index.
    DATA lv_before   TYPE string.
    DATA lv_behind   TYPE string.

    FIELD-SYMBOLS <data> TYPE any.
    DATA lv_xml LIKE xml.
      DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
      DATA lt_marker TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_marker.
      DATA lv_found LIKE abap_false.
      DATA ls_start LIKE LINE OF lt_marker.
        DATA lv_start_index LIKE sy-tabix.
      DATA ls_end TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker.
      DATA lr_data TYPE REF TO data.
      DATA lv_siblings LIKE abap_false.
        FIELD-SYMBOLS <temp88> LIKE LINE OF lt_node.
        DATA temp89 LIKE sy-tabix.
        FIELD-SYMBOLS <temp98> LIKE LINE OF lt_node.
        DATA temp99 LIKE sy-tabix.
        DATA temp7 TYPE xsdboolean.
      DATA lv_rows LIKE abap_false.
        FIELD-SYMBOLS <temp90> LIKE LINE OF lt_node.
        DATA temp91 LIKE sy-tabix.
        FIELD-SYMBOLS <temp100> LIKE LINE OF lt_node.
        DATA temp102 LIKE sy-tabix.
        DATA temp8 TYPE xsdboolean.
          DATA temp92 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker.
        FIELD-SYMBOLS <temp93> LIKE LINE OF lt_node.
        DATA temp94 LIKE sy-tabix.
        FIELD-SYMBOLS <temp104> LIKE LINE OF lt_node.
        DATA temp106 LIKE sy-tabix.
        DATA ls_first LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp107> LIKE LINE OF lt_node.
        DATA temp109 LIKE sy-tabix.
        DATA ls_first_end LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp110> LIKE LINE OF lt_node.
        DATA temp111 LIKE sy-tabix.
        DATA ls_last LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp112> LIKE LINE OF lt_node.
        DATA temp113 LIKE sy-tabix.
        FIELD-SYMBOLS <temp95> LIKE LINE OF lt_node.
        DATA temp96 LIKE sy-tabix.
        FIELD-SYMBOLS <temp114> LIKE LINE OF lt_node.
        DATA temp115 LIKE sy-tabix.
        DATA ls_row LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp116> LIKE LINE OF lt_node.
        DATA temp117 LIKE sy-tabix.
        FIELD-SYMBOLS <temp97> LIKE LINE OF lt_node.
        DATA temp98 LIKE sy-tabix.
        FIELD-SYMBOLS <temp99> LIKE LINE OF lt_node.
        DATA temp100 LIKE sy-tabix.
        FIELD-SYMBOLS <temp118> LIKE LINE OF lt_node.
        DATA temp119 LIKE sy-tabix.
        DATA temp101 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_marker.
        DATA ls_open_p LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp120> LIKE LINE OF lt_node.
        DATA temp121 LIKE sy-tabix.
        DATA ls_open_p_end LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp122> LIKE LINE OF lt_node.
        DATA temp123 LIKE sy-tabix.
        DATA ls_close_p LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp124> LIKE LINE OF lt_node.
        DATA temp125 LIKE sy-tabix.
        FIELD-SYMBOLS <temp103> LIKE LINE OF lt_node.
        DATA temp104 LIKE sy-tabix.
        FIELD-SYMBOLS <temp126> LIKE LINE OF lt_node.
        DATA temp127 LIKE sy-tabix.
        DATA temp105 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_index.
      DATA lv_shift TYPE i.
      DATA ls_done LIKE LINE OF lt_done.
          DATA temp107 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.
      DATA temp108 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.

    CLEAR result.
    CLEAR done.
    lv_xml = xml.
    DO.
      lt_node = nodes( lv_xml ).
      lt_marker = markers( xml    = lv_xml
                                 prefix = prefix
                                 nodes  = lt_node ).

      " the first marker from lv_from on that starts a block
      CLEAR lv_inner.
      lv_found = abap_false.
      LOOP AT lt_marker INTO ls_start WHERE offset >= lv_from AND kind <> `/`.
        lv_start_index = sy-tabix.
        lv_found = abap_true.
        EXIT.
      ENDLOOP.
      IF lv_found = abap_false.
        EXIT.
      ENDIF.
      " whatever is wrong with it, the search goes on behind it
      lv_from = ls_start-offset + strlen( ls_start-text ).

      ls_end = end_marker( markers = lt_marker
                                 start   = lv_start_index ).
      IF ls_end IS INITIAL.
        CONTINUE.
      ENDIF.

      " its data
      lr_data = lookup( path     = ls_start-name
                              contexts = contexts ).
      IF lr_data IS NOT BOUND.
        CONTINUE.
      ENDIF.
      ASSIGN lr_data->* TO <data>.
      IF ls_start-kind = `#` AND zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <data> ) <> `h`.
        CONTINUE.
      ENDIF.

      " its shape - the parents first: the downport takes no table expression in an ELSEIF
      lv_siblings = abap_false.
      IF ls_start-p <> 0 AND ls_end-p <> 0.
        temp89 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-p ASSIGNING <temp88>.
        sy-tabix = temp89.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp99 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-p ASSIGNING <temp98>.
        sy-tabix = temp99.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp7 = boolc( <temp88>-parent = <temp98>-parent ).
        lv_siblings = temp7.
      ENDIF.
      lv_rows = abap_false.
      IF ls_start-tr <> 0 AND ls_end-tr <> 0.
        temp91 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-tr ASSIGNING <temp90>.
        sy-tabix = temp91.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp102 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-tr ASSIGNING <temp100>.
        sy-tabix = temp102.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp8 = boolc( <temp90>-parent = <temp100>-parent ).
        lv_rows = temp8.
      ENDIF.
      CLEAR lt_p.
      " the content of a block that stood in one paragraph is runs without a
      " paragraph around them: two markers there stand in one paragraph as well
      IF ls_start-p = ls_end-p AND ( ls_start-p <> 0 OR ( ls_start-run <> 0 AND ls_end-run <> 0 ) ).
        " in one paragraph: each marker in a run of its own, then the runs between
        IF ls_start-run = 0 OR ls_end-run = 0.
          CONTINUE.
        ENDIF.
        IF ls_start-alone = abap_false OR ls_end-alone = abap_false.
          IF ls_end-alone = abap_false.
            temp92 = ls_end.
          ELSE.
            temp92 = ls_start.
          ENDIF.
          lv_xml = isolate( xml    = lv_xml
                            prefix = prefix
                            nodes  = lt_node
                            marker = temp92 ).
          lv_from = ls_start-offset.
          CONTINUE.
        ENDIF.
        temp94 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-run ASSIGNING <temp93>.
        sy-tabix = temp94.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp106 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-run ASSIGNING <temp104>.
        sy-tabix = temp106.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        IF <temp93>-parent <> <temp104>-parent.
          CONTINUE.
        ENDIF.
        temp109 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-run ASSIGNING <temp107>.
        sy-tabix = temp109.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_first = <temp107>.
        temp111 = sy-tabix.
        READ TABLE lt_node INDEX ls_first-match ASSIGNING <temp110>.
        sy-tabix = temp111.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_first_end = <temp110>.
        temp113 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-run ASSIGNING <temp112>.
        sy-tabix = temp113.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_last = <temp112>.
        lv_region = ls_first-offset.
        temp96 = sy-tabix.
        READ TABLE lt_node INDEX ls_last-match ASSIGNING <temp95>.
        sy-tabix = temp96.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp115 = sy-tabix.
        READ TABLE lt_node INDEX ls_last-match ASSIGNING <temp114>.
        sy-tabix = temp115.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_to = <temp95>-offset + <temp114>-length.
        lv_content = ls_first_end-offset + ls_first_end-length.
        lv_inner = substring( val = lv_xml
                              off = lv_content
                              len = ls_last-offset - lv_content ).

      ELSEIF lv_rows = abap_true AND ( ls_start-tr = ls_end-tr OR lv_siblings = abap_false ).
        " in one table row, or in two of one table: the rows without the markers
        temp117 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-tr ASSIGNING <temp116>.
        sy-tabix = temp117.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_row = <temp116>.
        temp98 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-tr ASSIGNING <temp97>.
        sy-tabix = temp98.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_region = <temp97>-offset.
        lv_content = lv_region.
        temp100 = sy-tabix.
        READ TABLE lt_node INDEX ls_row-match ASSIGNING <temp99>.
        sy-tabix = temp100.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp119 = sy-tabix.
        READ TABLE lt_node INDEX ls_row-match ASSIGNING <temp118>.
        sy-tabix = temp119.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_to = <temp99>-offset + <temp118>-length.
        CLEAR temp101.
        INSERT ls_start INTO TABLE temp101.
        INSERT ls_end INTO TABLE temp101.
        lv_inner = cut_markers( xml     = substring( val = lv_xml
                                                     off = lv_region
                                                     len = lv_to - lv_region )
                                offset  = lv_region
                                markers = temp101 ).

      ELSEIF lv_siblings = abap_true.
        " in two paragraphs of one parent: what stands between them
        temp121 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-p ASSIGNING <temp120>.
        sy-tabix = temp121.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_open_p = <temp120>.
        temp123 = sy-tabix.
        READ TABLE lt_node INDEX ls_open_p-match ASSIGNING <temp122>.
        sy-tabix = temp123.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_open_p_end = <temp122>.
        temp125 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-p ASSIGNING <temp124>.
        sy-tabix = temp125.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_close_p = <temp124>.
        lv_region = ls_open_p-offset.
        temp104 = sy-tabix.
        READ TABLE lt_node INDEX ls_close_p-match ASSIGNING <temp103>.
        sy-tabix = temp104.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp127 = sy-tabix.
        READ TABLE lt_node INDEX ls_close_p-match ASSIGNING <temp126>.
        sy-tabix = temp127.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_to = <temp103>-offset + <temp126>-length.
        lv_content = ls_open_p_end-offset + ls_open_p_end-length.
        lv_inner = substring( val = lv_xml
                              off = lv_content
                              len = ls_close_p-offset - lv_content ).
        CLEAR temp105.
        INSERT ls_start-p INTO TABLE temp105.
        INSERT ls_end-p INTO TABLE temp105.
        lt_p = temp105.

      ELSE.
        " the markers stand where no block can be cut out
        CONTINUE.
      ENDIF.

      IF ls_start-kind = `#`.
        lv_expanded = repeat_rows( xml      = lv_inner
                                   prefix   = prefix
                                   contexts = contexts
                                   table    = lr_data ).
      ELSEIF ( ls_start-kind = `?` AND <data> IS NOT INITIAL ) OR ( ls_start-kind = `!` AND <data> IS INITIAL ).
        lv_expanded = process( xml      = lv_inner
                               prefix   = prefix
                               contexts = contexts ).
      ELSE.
        lv_expanded = ``.
      ENDIF.
      left_over( EXPORTING xml     = lv_xml
                           from    = lv_region
                           content = lv_content
                           to      = lv_to
                           kept    = lv_expanded
                           prefix  = prefix
                           nodes   = lt_node
                           ps      = lt_p
                 IMPORTING before  = lv_before
                           behind  = lv_behind ).
      lv_expanded = lv_before && lv_expanded && lv_behind.
      lv_xml = substring( val = lv_xml
                          len = lv_region )
            && lv_expanded
            && substring( val = lv_xml
                          off = lv_to ).
      " the ranges in the block went with it, those behind it move
      lv_shift = strlen( lv_expanded ) - ( lv_to - lv_region ).
      CLEAR lt_kept.
      LOOP AT lt_done INTO ls_done.
        IF ls_done-to <= lv_region.
          INSERT ls_done INTO TABLE lt_kept.
        ELSEIF ls_done-from >= lv_to.
          CLEAR temp107.
          temp107-from = ls_done-from + lv_shift.
          temp107-to = ls_done-to + lv_shift.
          INSERT temp107 INTO TABLE lt_kept.
        ENDIF.
      ENDLOOP.
      CLEAR temp108.
      temp108-from = lv_region.
      temp108-to = lv_region + strlen( lv_expanded ).
      INSERT temp108 INTO TABLE lt_kept.
      SORT lt_kept BY from.
      lt_done = lt_kept.
      lv_from = lv_region + strlen( lv_expanded ).
    ENDDO.

    result = lv_xml.
    done = lt_done.

  ENDMETHOD.

  METHOD left_over.

    TYPES:
      BEGIN OF ty_s_half,
        name   TYPE string,
        id     TYPE string,
        text   TYPE string,
        offset TYPE i,
      END OF ty_s_half.

    TYPES temp4 TYPE STANDARD TABLE OF ty_s_half WITH DEFAULT KEY.
DATA lt_half TYPE temp4.
    TYPES temp5 TYPE STANDARD TABLE OF ty_s_half WITH DEFAULT KEY.
DATA lt_kept TYPE temp5.
    DATA lv_piece TYPE string.
      DATA temp128 TYPE string_table.
      DATA temp109 LIKE temp128.
      DATA lv_text LIKE LINE OF temp109.
        DATA lv_kept TYPE abap_bool.
        DATA temp9 TYPE xsdboolean.
        DATA temp110 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
        DATA ls_tag LIKE LINE OF temp110.
          DATA temp111 TYPE ty_s_half.
          DATA ls_half LIKE temp111.
        DATA temp112 LIKE sy-subrc.
        DATA temp113 LIKE sy-tabix.
        DATA lv_gone LIKE abap_false.
        DATA ls_other LIKE LINE OF lt_half.
          DATA temp114 LIKE sy-subrc.
          DATA temp115 LIKE sy-tabix.
            DATA temp10 TYPE xsdboolean.
    DATA lv_p LIKE LINE OF ps.
      DATA lv_break TYPE string.

    CLEAR before.
    CLEAR behind.

    " the bookmarks of the piece, and those of what it became
    lv_piece = substring( val = xml
                                off = from
                                len = to - from ).
    IF find( val = lv_piece
             sub = |<{ prefix }bookmark| ) >= 0.
      CLEAR temp128.
      INSERT lv_piece INTO TABLE temp128.
      INSERT kept INTO TABLE temp128.
      temp109 = temp128.
      LOOP AT temp109 INTO lv_text.
        temp9 = boolc( sy-tabix = 2 ).
        lv_kept = temp9.
        temp110 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_text ).
        LOOP AT temp110 INTO ls_tag
             WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
               AND ( name = |{ prefix }bookmarkStart| OR name = |{ prefix }bookmarkEnd| ).
          CLEAR temp111.
          temp111-name = ls_tag-name.
          temp111-offset = ls_tag-offset + from.
          temp111-text = substring( val = lv_text off = ls_tag-offset len = ls_tag-length ).
          ls_half = temp111.
          ls_half-id = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = ls_half-text
                                                            name = |{ prefix }id| ).
          IF lv_kept = abap_true.
            INSERT ls_half INTO TABLE lt_kept.
          ELSE.
            INSERT ls_half INTO TABLE lt_half.
          ENDIF.
        ENDLOOP.
      ENDLOOP.
      LOOP AT lt_half INTO ls_half.
        temp113 = sy-tabix.
        READ TABLE lt_kept WITH KEY name = ls_half-name id = ls_half-id TRANSPORTING NO FIELDS.
        temp112 = sy-subrc.
        sy-tabix = temp113.
        IF temp112 = 0.
          CONTINUE.
        ENDIF.
        " both halves go: the bookmark stood in what goes - unless it goes from
        " the one marker to the other, around what stays
        lv_gone = abap_false.
        LOOP AT lt_half INTO ls_other WHERE id = ls_half-id AND name <> ls_half-name.
          temp115 = sy-tabix.
          READ TABLE lt_kept WITH KEY name = ls_other-name id = ls_other-id TRANSPORTING NO FIELDS.
          temp114 = sy-subrc.
          sy-tabix = temp115.
          IF NOT temp114 = 0.
            temp10 = boolc( kept IS INITIAL OR nmin( val1 = ls_half-offset
val2 = ls_other-offset ) >= content
OR nmax( val1 = ls_half-offset
val2 = ls_other-offset ) < content ).
            lv_gone = temp10.
          ENDIF.
        ENDLOOP.
        IF lv_gone = abap_true.
          CONTINUE.
        ENDIF.
        IF ls_half-offset < content.
          before = before && ls_half-text.
        ELSE.
          behind = behind && ls_half-text.
        ENDIF.
      ENDLOOP.
    ENDIF.

    " the paragraphs of the markers go, a section that ends in one of them does not
    LOOP AT ps INTO lv_p.
      lv_break = section_break( xml    = xml
                                      prefix = prefix
                                      nodes  = nodes
                                      p      = lv_p ).
      IF sy-tabix = 1.
        before = before && lv_break.
      ELSE.
        behind = behind && lv_break.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD section_break.

    DATA ls_node LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp130> LIKE LINE OF nodes.
    DATA temp131 LIKE sy-tabix.
      DATA ls_properties LIKE LINE OF nodes.
      FIELD-SYMBOLS <temp132> LIKE LINE OF nodes.
      DATA temp133 LIKE sy-tabix.
      DATA ls_end LIKE ls_node.
        FIELD-SYMBOLS <temp116> LIKE LINE OF nodes.
        DATA temp117 LIKE sy-tabix.
    temp131 = sy-tabix.
    READ TABLE nodes INDEX p ASSIGNING <temp130>.
    sy-tabix = temp131.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    LOOP AT nodes INTO ls_node FROM p + 1 TO <temp130>-match
         WHERE name = |{ prefix }sectPr| AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
      temp133 = sy-tabix.
      READ TABLE nodes INDEX ls_node-parent ASSIGNING <temp132>.
      sy-tabix = temp133.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_properties = <temp132>.
      IF ls_properties-name <> |{ prefix }pPr| OR ls_properties-parent <> p.
        CONTINUE.
      ENDIF.
      ls_end = ls_node.
      IF ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        temp117 = sy-tabix.
        READ TABLE nodes INDEX ls_node-match ASSIGNING <temp116>.
        sy-tabix = temp117.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_end = <temp116>.
      ENDIF.
      result = |<{ prefix }p><{ prefix }pPr>|
            && substring( val = xml
                          off = ls_node-offset
                          len = ls_end-offset + ls_end-length - ls_node-offset )
            && |</{ prefix }pPr></{ prefix }p>|.
      RETURN.
    ENDLOOP.

  ENDMETHOD.

  METHOD repeat_rows.

    FIELD-SYMBOLS <table> TYPE ANY TABLE.
    FIELD-SYMBOLS <row> TYPE ANY.
      DATA lt_context LIKE contexts.
      DATA temp118 TYPE REF TO data.

    ASSIGN table->* TO <table>.
    LOOP AT <table> ASSIGNING <row>.
      lt_context = contexts.
GET REFERENCE OF <row> INTO temp118.
INSERT temp118 INTO TABLE lt_context.
      result = result && process( xml      = xml
                                  prefix   = prefix
                                  contexts = lt_context ).
    ENDLOOP.

  ENDMETHOD.

  METHOD markers.

    DATA lv_kind TYPE string.

    DATA lv_t TYPE string.
    DATA ls_node LIKE LINE OF nodes.
      DATA lv_t_index LIKE sy-tabix.
      DATA lv_start TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-offset.
      DATA lv_text TYPE string.
      FIELD-SYMBOLS <temp134> LIKE LINE OF nodes.
      DATA temp135 LIKE sy-tabix.
      DATA temp119 TYPE ty_s_marker.
      DATA ls_marker LIKE temp119.
      DATA lv_parent LIKE ls_node-parent.
      FIELD-SYMBOLS <temp120> LIKE LINE OF nodes.
      DATA temp121 LIKE sy-tabix.
        DATA lv_name TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-name.
        FIELD-SYMBOLS <temp136> LIKE LINE OF nodes.
        DATA temp137 LIKE sy-tabix.
        FIELD-SYMBOLS <temp122> LIKE LINE OF nodes.
        DATA temp123 LIKE sy-tabix.
      DATA lv_at TYPE i.
        DATA lv_open TYPE i.
        DATA lv_close TYPE i.
        DATA lv_placeholder TYPE string.
          DATA lv_is_text LIKE abap_false.
    lv_t = |{ prefix }t|.
    LOOP AT nodes INTO ls_node WHERE name = lv_t AND kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
      lv_t_index = sy-tabix.
      lv_start = ls_node-offset + ls_node-length.
      temp135 = sy-tabix.
      READ TABLE nodes INDEX ls_node-match ASSIGNING <temp134>.
      sy-tabix = temp135.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      lv_text = substring( val = xml
                                 off = lv_start
                                 len = <temp134>-offset - lv_start ).
      IF find( val = lv_text
               sub = `{` ) < 0.
        CONTINUE.
      ENDIF.

      " the run, the paragraph and the row it stands in
      CLEAR temp119.
      temp119-t = lv_t_index.
      temp119-t_offset = ls_node-offset.
      temp119-t_length = ls_node-length.
      ls_marker = temp119.
      lv_parent = ls_node-parent.
      IF lv_parent > 0.
        temp121 = sy-tabix.
        READ TABLE nodes INDEX lv_parent ASSIGNING <temp120>.
        sy-tabix = temp121.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_parent > 0 AND <temp120>-name = |{ prefix }r|.
        ls_marker-run = lv_parent.
      ENDIF.
      WHILE lv_parent > 0.
        temp137 = sy-tabix.
        READ TABLE nodes INDEX lv_parent ASSIGNING <temp136>.
        sy-tabix = temp137.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_name = <temp136>-name.
        IF ls_marker-p = 0 AND lv_name = |{ prefix }p|.
          ls_marker-p = lv_parent.
        ELSEIF ls_marker-tr = 0 AND lv_name = |{ prefix }tr|.
          ls_marker-tr = lv_parent.
        ENDIF.
        temp123 = sy-tabix.
        READ TABLE nodes INDEX lv_parent ASSIGNING <temp122>.
        sy-tabix = temp123.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_parent = <temp122>-parent.
      ENDWHILE.

      lv_at = 0.
      DO.
        lv_open = find( val = lv_text
                              sub = `{`
                              off = lv_at ).
        IF lv_open < 0.
          EXIT.
        ENDIF.
        lv_close = find( val = lv_text
                               sub = `}`
                               off = lv_open ).
        IF lv_close < 0.
          EXIT.
        ENDIF.
        lv_placeholder = substring( val = lv_text
                                          off = lv_open
                                          len = lv_close - lv_open + 1 ).
        lv_at = lv_open + 1.
        IF is_placeholder( lv_placeholder ) = abap_false.
          CONTINUE.
        ENDIF.
        lv_kind = lv_placeholder+1(1).
        IF lv_kind NA `#?!/`.
          CONTINUE.
        ENDIF.
        ls_marker-text = lv_placeholder.
        ls_marker-kind = lv_kind.
        ls_marker-name = to_upper( substring( val = lv_placeholder
                                              off = 2
                                              len = strlen( lv_placeholder ) - 3 ) ).
        ls_marker-offset = lv_start + lv_open.
        ls_marker-alone = abap_false.
        IF ls_marker-run <> 0 AND lv_text = lv_placeholder.
          lv_is_text = abap_false.
          text_run( EXPORTING xml     = xml
                              nodes   = nodes
                              run     = ls_marker-run
                              prefix  = prefix
                    IMPORTING is_text = lv_is_text ).
          ls_marker-alone = lv_is_text.
        ENDIF.
        INSERT ls_marker INTO TABLE result.
        lv_at = lv_close + 1.
      ENDDO.
    ENDLOOP.

  ENDMETHOD.

  METHOD isolate.

    DATA lv_rpr TYPE string.

    DATA ls_run LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp138> LIKE LINE OF nodes.
    DATA temp139 LIKE sy-tabix.
    DATA ls_run_end LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp140> LIKE LINE OF nodes.
    DATA temp141 LIKE sy-tabix.
    DATA ls_t LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp142> LIKE LINE OF nodes.
    DATA temp143 LIKE sy-tabix.
    DATA ls_t_end LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp144> LIKE LINE OF nodes.
    DATA temp145 LIKE sy-tabix.
    DATA lv_index TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-run.
      DATA ls_child LIKE LINE OF nodes.
      FIELD-SYMBOLS <temp146> LIKE LINE OF nodes.
      DATA temp147 LIKE sy-tabix.
        DATA temp124 TYPE i.
          FIELD-SYMBOLS <temp148> LIKE LINE OF nodes.
          DATA temp149 LIKE sy-tabix.
          FIELD-SYMBOLS <temp15> LIKE LINE OF nodes.
          DATA temp16 LIKE sy-tabix.
        DATA lv_rpr_end LIKE temp124.
      DATA temp125 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-run.
    DATA lv_open TYPE string.
    DATA lv_close TYPE string.
    DATA lv_t_open TYPE string.
    DATA lv_t_close TYPE string.
    DATA lv_pre TYPE string.
    DATA lv_post TYPE string.
    DATA lv_text_from TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-offset.
    DATA lv_before TYPE string.
    DATA lv_marker_end TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-offset.
    DATA lv_after TYPE string.
    temp139 = sy-tabix.
    READ TABLE nodes INDEX marker-run ASSIGNING <temp138>.
    sy-tabix = temp139.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_run = <temp138>.
    temp141 = sy-tabix.
    READ TABLE nodes INDEX ls_run-match ASSIGNING <temp140>.
    sy-tabix = temp141.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_run_end = <temp140>.
    temp143 = sy-tabix.
    READ TABLE nodes INDEX marker-t ASSIGNING <temp142>.
    sy-tabix = temp143.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_t = <temp142>.
    temp145 = sy-tabix.
    READ TABLE nodes INDEX ls_t-match ASSIGNING <temp144>.
    sy-tabix = temp145.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_t_end = <temp144>.

    " the run properties go with every piece
    lv_index = marker-run + 1.
    WHILE lv_index < ls_run-match.
      temp147 = sy-tabix.
      READ TABLE nodes INDEX lv_index ASSIGNING <temp146>.
      sy-tabix = temp147.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_child = <temp146>.
      IF ls_child-name = |{ prefix }rPr|.
        IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
          temp149 = sy-tabix.
          READ TABLE nodes INDEX ls_child-match ASSIGNING <temp148>.
          sy-tabix = temp149.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          temp16 = sy-tabix.
          READ TABLE nodes INDEX ls_child-match ASSIGNING <temp15>.
          sy-tabix = temp16.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          temp124 = <temp148>-offset + <temp15>-length.
        ELSE.
          temp124 = ls_child-offset + ls_child-length.
        ENDIF.
        lv_rpr_end = temp124.
        lv_rpr = substring( val = xml
                            off = ls_child-offset
                            len = lv_rpr_end - ls_child-offset ).
        EXIT.
      ENDIF.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
        temp125 = ls_child-match + 1.
      ELSE.
        temp125 = lv_index + 1.
      ENDIF.
      lv_index = temp125.
    ENDWHILE.

    lv_open = substring( val = xml
                               off = ls_run-offset
                               len = ls_run-length ).
    lv_close = substring( val = xml
                                off = ls_run_end-offset
                                len = ls_run_end-length ).
    lv_t_open = preserve( substring( val = xml
                                           off = ls_t-offset
                                           len = ls_t-length ) ).
    lv_t_close = substring( val = xml
                                  off = ls_t_end-offset
                                  len = ls_t_end-length ).
    " what stands in the run before the w:t, and after it
    lv_pre = substring( val = xml
                              off = ls_run-offset + ls_run-length
                              len = ls_t-offset - ls_run-offset - ls_run-length ).
    lv_post = substring( val = xml
                               off = ls_t_end-offset + ls_t_end-length
                               len = ls_run_end-offset - ls_t_end-offset - ls_t_end-length ).
    lv_text_from = ls_t-offset + ls_t-length.
    lv_before = substring( val = xml
                                 off = lv_text_from
                                 len = marker-offset - lv_text_from ).
    lv_marker_end = marker-offset + strlen( marker-text ).
    lv_after = substring( val = xml
                                off = lv_marker_end
                                len = ls_t_end-offset - lv_marker_end ).

    result = substring( val = xml
                        len = ls_run-offset ).
    IF lv_before IS NOT INITIAL OR lv_pre <> lv_rpr.
      result = result && lv_open && lv_pre && lv_t_open && lv_before && lv_t_close && lv_close.
    ENDIF.
    result = result && lv_open && lv_rpr && lv_t_open && marker-text && lv_t_close && lv_close.
    IF lv_after IS NOT INITIAL OR lv_post IS NOT INITIAL.
      result = result && lv_open && lv_rpr && lv_t_open && lv_after && lv_t_close && lv_post && lv_close.
    ENDIF.
    result = result && substring( val = xml
                                  off = ls_run_end-offset + ls_run_end-length ).

  ENDMETHOD.

  METHOD cut_markers.

    DATA lv_from TYPE i.
    DATA lv_t    TYPE i.

    " the markers in the order of the text; the w:t they stood in keeps its blanks
    DATA lt_marker LIKE markers.
    DATA ls_marker LIKE LINE OF lt_marker.
        DATA lv_tag_at TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-t_offset.
      DATA lv_at TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-offset.
    lt_marker = markers.
    SORT lt_marker BY offset.
    lv_t = -1.
    LOOP AT lt_marker INTO ls_marker.
      IF ls_marker-t_offset <> lv_t.
        lv_tag_at = ls_marker-t_offset - offset.
        result = result && substring( val = xml
                                      off = lv_from
                                      len = lv_tag_at - lv_from )
              && preserve( substring( val = xml
                                      off = lv_tag_at
                                      len = ls_marker-t_length ) ).
        lv_from = lv_tag_at + ls_marker-t_length.
        lv_t = ls_marker-t_offset.
      ENDIF.
      lv_at = ls_marker-offset - offset.
      result = result && substring( val = xml
                                    off = lv_from
                                    len = lv_at - lv_from ).
      lv_from = lv_at + strlen( ls_marker-text ).
    ENDLOOP.
    result = result && substring( val = xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD tidy.

    TYPES:
      BEGIN OF ty_s_change,
        from TYPE i,
        to   TYPE i,
        text TYPE string,
      END OF ty_s_change.

    TYPES temp6 TYPE STANDARD TABLE OF ty_s_change WITH DEFAULT KEY.
DATA lt_change TYPE temp6.
    DATA lv_result TYPE string.
    DATA lv_last   TYPE string.
    DATA lv_has    TYPE abap_bool.
    DATA lv_from   TYPE i.
    DATA lv_behind TYPE i.
    DATA lv_before TYPE string.
    DATA lv_halves TYPE string.
    DATA lv_p TYPE string.
    DATA lv_tbl TYPE string.
    DATA lv_tr TYPE string.
    DATA lv_sdt TYPE string.
    DATA lv_empty_p TYPE string.
    DATA temp126 TYPE string_table.
    DATA temp150 LIKE LINE OF temp126.
    DATA temp151 LIKE LINE OF temp126.
    DATA lt_content LIKE temp126.
    DATA temp128 TYPE string_table.
    DATA temp152 LIKE LINE OF temp128.
    DATA temp153 LIKE LINE OF temp128.
    DATA temp154 LIKE LINE OF temp128.
    DATA temp155 LIKE LINE OF temp128.
    DATA temp156 LIKE LINE OF temp128.
    DATA lt_holder LIKE temp128.
    DATA lt_block LIKE lt_holder.
    DATA temp130 LIKE LINE OF lt_block.
    DATA temp131 LIKE LINE OF lt_block.
      DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
      DATA ls_node LIKE LINE OF lt_node.
        DATA lv_index LIKE sy-tabix.
        DATA ls_end LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp157> LIKE LINE OF lt_node.
        DATA temp158 LIKE sy-tabix.
          DATA lv_around TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-parent.
          FIELD-SYMBOLS <temp159> LIKE LINE OF lt_node.
          DATA temp160 LIKE sy-tabix.
            DATA lv_around_name TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-name.
            FIELD-SYMBOLS <temp161> LIKE LINE OF lt_node.
            DATA temp162 LIKE sy-tabix.
            DATA temp132 LIKE sy-subrc.
            DATA temp133 LIKE sy-tabix.
              DATA temp134 TYPE ty_s_change.
        DATA temp135 LIKE sy-subrc.
        DATA temp136 LIKE sy-tabix.
        DATA lv_child TYPE i.
          DATA ls_child LIKE LINE OF lt_node.
          FIELD-SYMBOLS <temp163> LIKE LINE OF lt_node.
          DATA temp164 LIKE sy-tabix.
            DATA temp137 LIKE sy-subrc.
            DATA temp138 LIKE sy-tabix.
          DATA temp139 TYPE i.
          DATA lv_row LIKE abap_false.
            DATA lv_parent LIKE ls_child-parent.
            DATA lv_above TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-name.
            FIELD-SYMBOLS <temp165> LIKE LINE OF lt_node.
            DATA temp166 LIKE sy-tabix.
              FIELD-SYMBOLS <temp140> LIKE LINE OF lt_node.
              DATA temp141 LIKE sy-tabix.
              FIELD-SYMBOLS <temp142> LIKE LINE OF lt_node.
              DATA temp143 LIKE sy-tabix.
            DATA temp144 TYPE ty_s_change.
          DATA temp145 TYPE ty_s_change.
      DATA ls_change LIKE LINE OF lt_change.

    result = xml.
    lv_p = |{ prefix }p|.
    lv_tbl = |{ prefix }tbl|.
    lv_tr = |{ prefix }tr|.
    lv_sdt = |{ prefix }sdt|.
    lv_empty_p = |<{ prefix }p/>|.
    " what may stand behind the last paragraph of a cell without being content:
    " the end of a bookmark, of a comment, of a permission ...
    CLEAR temp126.
    INSERT lv_p INTO TABLE temp126.
    INSERT lv_tbl INTO TABLE temp126.
    INSERT lv_sdt INTO TABLE temp126.
    temp150 = |{ prefix }customXml|.
    INSERT temp150 INTO TABLE temp126.
    temp151 = |{ prefix }altChunk|.
    INSERT temp151 INTO TABLE temp126.
    lt_content = temp126.
    CLEAR temp128.
    temp152 = |{ prefix }hdr|.
    INSERT temp152 INTO TABLE temp128.
    temp153 = |{ prefix }ftr|.
    INSERT temp153 INTO TABLE temp128.
    temp154 = |{ prefix }footnote|.
    INSERT temp154 INTO TABLE temp128.
    temp155 = |{ prefix }endnote|.
    INSERT temp155 INTO TABLE temp128.
    temp156 = |{ prefix }txbxContent|.
    INSERT temp156 INTO TABLE temp128.
    lt_holder = temp128.
    " a content control beside the paragraphs, not one of runs, rows or cells
    lt_block = lt_holder.
    temp130 = |{ prefix }body|.
    INSERT temp130 INTO TABLE lt_block.
    temp131 = |{ prefix }tc|.
    INSERT temp131 INTO TABLE lt_block.
    " again until nothing changes: the holder of a table that went may be empty then
    DO.
      lt_node = nodes( result ).
      CLEAR lt_change.
      lv_behind = 0.
      LOOP AT lt_node INTO ls_node WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
        lv_index = sy-tabix.
        temp158 = sy-tabix.
        READ TABLE lt_node INDEX ls_node-match ASSIGNING <temp157>.
        sy-tabix = temp158.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_end = <temp157>.
        IF ls_node-offset < lv_behind.
          " it goes with the table around it
          CONTINUE.
        ENDIF.
        IF ls_node-name = |{ prefix }sdtContent| AND ls_node-match = lv_index + 1 AND ls_node-parent > 0.
          " a content control that lost its last paragraph
          temp160 = sy-tabix.
          READ TABLE lt_node INDEX ls_node-parent ASSIGNING <temp159>.
          sy-tabix = temp160.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          lv_around = <temp159>-parent.
          IF lv_around > 0.
            temp162 = sy-tabix.
            READ TABLE lt_node INDEX lv_around ASSIGNING <temp161>.
            sy-tabix = temp162.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            lv_around_name = <temp161>-name.
            temp133 = sy-tabix.
            READ TABLE lt_block WITH KEY table_line = lv_around_name TRANSPORTING NO FIELDS.
            temp132 = sy-subrc.
            sy-tabix = temp133.
            IF temp132 = 0.
              CLEAR temp134.
              temp134-from = ls_end-offset.
              temp134-to = ls_end-offset.
              temp134-text = lv_empty_p.
              INSERT temp134 INTO TABLE lt_change.
            ENDIF.
          ENDIF.
          CONTINUE.
        ENDIF.
        IF ls_node-name <> lv_tbl AND ls_node-name <> |{ prefix }tc|.
          temp136 = sy-tabix.
          READ TABLE lt_holder WITH KEY table_line = ls_node-name TRANSPORTING NO FIELDS.
          temp135 = sy-subrc.
          sy-tabix = temp136.
        ENDIF.
        IF ls_node-name <> lv_tbl AND ls_node-name <> |{ prefix }tc|
            AND NOT temp135 = 0.
          CONTINUE.
        ENDIF.
        " the element children: the last one of content, and whether there is one
        CLEAR lv_last.
        lv_has = abap_false.
        lv_child = lv_index + 1.
        WHILE lv_child < ls_node-match.
          temp164 = sy-tabix.
          READ TABLE lt_node INDEX lv_child ASSIGNING <temp163>.
          sy-tabix = temp164.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          ls_child = <temp163>.
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
            temp138 = sy-tabix.
            READ TABLE lt_content WITH KEY table_line = ls_child-name TRANSPORTING NO FIELDS.
            temp137 = sy-subrc.
            sy-tabix = temp138.
            IF temp137 = 0.
              lv_last = ls_child-name.
            ENDIF.
            IF ls_child-name = lv_p OR ls_child-name = lv_tbl OR ls_child-name = lv_sdt.
              lv_has = abap_true.
            ENDIF.
          ENDIF.
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
            temp139 = ls_child-match + 1.
          ELSE.
            temp139 = lv_child + 1.
          ENDIF.
          lv_child = temp139.
        ENDWHILE.

        IF ls_node-name = lv_tbl.
          " its rows, also those in a content control: not those of a table in a cell
          lv_row = abap_false.
          LOOP AT lt_node INTO ls_child FROM lv_index + 1 TO ls_node-match
               WHERE name = lv_tr AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
            lv_parent = ls_child-parent.
            temp166 = sy-tabix.
            READ TABLE lt_node INDEX lv_parent ASSIGNING <temp165>.
            sy-tabix = temp166.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            lv_above = <temp165>-name.
            WHILE lv_above <> lv_tbl.
              temp141 = sy-tabix.
              READ TABLE lt_node INDEX lv_parent ASSIGNING <temp140>.
              sy-tabix = temp141.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              lv_parent = <temp140>-parent.
              temp143 = sy-tabix.
              READ TABLE lt_node INDEX lv_parent ASSIGNING <temp142>.
              sy-tabix = temp143.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              lv_above = <temp142>-name.
            ENDWHILE.
            IF lv_parent = lv_index.
              lv_row = abap_true.
              EXIT.
            ENDIF.
          ENDLOOP.
          IF lv_row = abap_false.
            " a table without a row
            lv_behind = ls_end-offset + ls_end-length.
            left_over( EXPORTING xml     = result
                                 from    = ls_node-offset
                                 content = ls_node-offset
                                 to      = lv_behind
                                 kept    = ``
                                 prefix  = prefix
                       IMPORTING before  = lv_before
                                 behind  = lv_halves ).
            CLEAR temp144.
            temp144-from = ls_node-offset.
            temp144-to = lv_behind.
            temp144-text = lv_before && lv_halves.
            INSERT temp144 INTO TABLE lt_change.
          ENDIF.
        ELSEIF ( ls_node-name = |{ prefix }tc| AND lv_last <> lv_p AND lv_last <> lv_sdt )
            OR ( ls_node-name <> |{ prefix }tc| AND lv_has = abap_false ).
          CLEAR temp145.
          temp145-from = ls_end-offset.
          temp145-to = ls_end-offset.
          temp145-text = lv_empty_p.
          INSERT temp145 INTO TABLE lt_change.
        ENDIF.
      ENDLOOP.
      IF lt_change IS INITIAL.
        RETURN.
      ENDIF.
      " a cell is changed at its end, behind the changes in it
      SORT lt_change BY from.
      lv_result = ``.
      lv_from = 0.
      LOOP AT lt_change INTO ls_change.
        lv_result = lv_result && substring( val = result
                                            off = lv_from
                                            len = ls_change-from - lv_from ) && ls_change-text.
        lv_from = ls_change-to.
      ENDLOOP.
      result = lv_result && substring( val = result
                                       off = lv_from ).
    ENDDO.

  ENDMETHOD.

  METHOD images.

    DATA lv_from TYPE i.

    DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
    DATA lv_drawing TYPE string.
    DATA ls_node LIKE LINE OF lt_node.
      DATA lv_tag TYPE string.
      DATA lv_descr TYPE string.
      DATA lv_parent LIKE ls_node-parent.
        FIELD-SYMBOLS <temp146> LIKE LINE OF lt_node.
        DATA temp147 LIKE sy-tabix.
        FIELD-SYMBOLS <temp148> LIKE LINE OF lt_node.
        DATA temp149 LIKE sy-tabix.
      FIELD-SYMBOLS <temp150> LIKE LINE OF lt_node.
      DATA temp151 LIKE sy-tabix.
      FIELD-SYMBOLS <temp167> LIKE LINE OF lt_node.
      DATA temp168 LIKE sy-tabix.
      DATA ls_open LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp169> LIKE LINE OF lt_node.
      DATA temp170 LIKE sy-tabix.
      DATA ls_close LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp171> LIKE LINE OF lt_node.
      DATA temp172 LIKE sy-tabix.
      DATA lv_run LIKE ls_open-parent.
      DATA lv_only LIKE abap_false.
      FIELD-SYMBOLS <temp152> LIKE LINE OF lt_node.
      DATA temp153 LIKE sy-tabix.
      FIELD-SYMBOLS <temp173> LIKE LINE OF lt_node.
      DATA temp174 LIKE sy-tabix.
        DATA lv_child TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-parent.
        DATA lv_run_end TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-match.
        FIELD-SYMBOLS <temp175> LIKE LINE OF lt_node.
        DATA temp176 LIKE sy-tabix.
          DATA ls_child LIKE LINE OF lt_node.
          FIELD-SYMBOLS <temp177> LIKE LINE OF lt_node.
          DATA temp178 LIKE sy-tabix.
          DATA temp154 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-parent.
      DATA lr_value TYPE REF TO data.
      FIELD-SYMBOLS <image> TYPE data.
      DATA lv_new TYPE string.
        DATA lv_shown TYPE string.
          DATA lv_id TYPE string.
        FIELD-SYMBOLS <temp155> LIKE LINE OF lt_node.
        DATA temp156 LIKE sy-tabix.
        FIELD-SYMBOLS <temp157> LIKE LINE OF lt_node.
        DATA temp158 LIKE sy-tabix.
    lt_node = nodes( xml ).
    lv_drawing = |{ prefix }drawing|.
    LOOP AT lt_node INTO ls_node
         WHERE ( kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open )
           AND ( name = `docPr` OR name CP `*:docPr` ).
      lv_tag = substring( val = xml
                                off = ls_node-offset
                                len = ls_node-length ).
      lv_descr = condense( zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                      name = `descr` ) ).
      IF is_placeholder( lv_descr ) = abap_false OR lv_descr+1(1) CA `#?!/:`.
        CONTINUE.
      ENDIF.
      " the drawing it describes
      " no table expression in the condition of the WHILE: the downport reads it once
      lv_parent = ls_node-parent.
      WHILE lv_parent > 0.
        temp147 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp146>.
        sy-tabix = temp147.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        IF <temp146>-name = lv_drawing.
          EXIT.
        ENDIF.
        temp149 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp148>.
        sy-tabix = temp149.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_parent = <temp148>-parent.
      ENDWHILE.
      IF NOT ( lv_parent = 0 ).
        temp151 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp150>.
        sy-tabix = temp151.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF NOT ( lv_parent = 0 ) AND NOT ( <temp150>-match = 0 ).
        temp168 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp167>.
        sy-tabix = temp168.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_parent = 0 OR <temp150>-match = 0 OR <temp167>-offset < lv_from.
        CONTINUE.
      ENDIF.
      temp170 = sy-tabix.
      READ TABLE lt_node INDEX lv_parent ASSIGNING <temp169>.
      sy-tabix = temp170.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_open = <temp169>.
      temp172 = sy-tabix.
      READ TABLE lt_node INDEX ls_open-match ASSIGNING <temp171>.
      sy-tabix = temp172.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_close = <temp171>.
      " the run that holds nothing but the drawing goes with it when the picture goes
      lv_run = ls_open-parent.
      lv_only = abap_false.
      IF lv_run > 0.
        temp153 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp152>.
        sy-tabix = temp153.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_run > 0 AND <temp152>-name = |{ prefix }r|.
        temp174 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp173>.
        sy-tabix = temp174.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_run > 0 AND <temp152>-name = |{ prefix }r| AND <temp173>-match > 0.
        lv_only = abap_true.
        lv_child = lv_run + 1.
        temp176 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp175>.
        sy-tabix = temp176.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_run_end = <temp175>-match.
        WHILE lv_child < lv_run_end.
          temp178 = sy-tabix.
          READ TABLE lt_node INDEX lv_child ASSIGNING <temp177>.
          sy-tabix = temp178.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          ls_child = <temp177>.
          IF lv_child <> lv_parent AND ls_child-name <> |{ prefix }rPr|.
            lv_only = abap_false.
          ENDIF.
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
            temp154 = ls_child-match + 1.
          ELSE.
            temp154 = lv_child + 1.
          ENDIF.
          lv_child = temp154.
        ENDWHILE.
      ENDIF.

      lr_value = lookup( path     = substring( val = lv_descr
                                                     off = 1
                                                     len = strlen( lv_descr ) - 2 )
                               contexts = contexts ).
      IF lr_value IS NOT BOUND.
        report( lv_descr ).
        CONTINUE.
      ENDIF.
      ASSIGN lr_value->* TO <image>.
      IF zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <image> ) <> `y`.
        report( lv_descr ).
        CONTINUE.
      ENDIF.

      lv_new = ``.
      IF <image> IS NOT INITIAL.
        lv_shown = substring( val = xml
                                    off = ls_open-offset
                                    len = ls_close-offset + ls_close-length - ls_open-offset ).
        " a chart or a shape has no picture the image could go into
        IF find( val = lv_shown
                 sub = `:blip` ) >= 0.
          lv_id = add_image( <image> ).
        ELSE.
          CLEAR lv_id.
        ENDIF.
        IF lv_id IS INITIAL.
          report( lv_descr ).
          CONTINUE.
        ENDIF.
        " the drawing with the alternative text emptied and the new image
        lv_new = show_image( drawing     = lv_shown
                             id          = lv_id
                             placeholder = lv_descr ).
      ENDIF.
      IF lv_new IS INITIAL AND lv_only = abap_true.
        temp156 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp155>.
        sy-tabix = temp156.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_open = <temp155>.
        temp158 = sy-tabix.
        READ TABLE lt_node INDEX ls_open-match ASSIGNING <temp157>.
        sy-tabix = temp158.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_close = <temp157>.
      ENDIF.
      result = result && substring( val = xml
                                    off = lv_from
                                    len = ls_open-offset - lv_from ) && lv_new.
      lv_from = ls_close-offset + ls_close-length.
    ENDLOOP.
    result = result && substring( val = xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD show_image.

    DATA lt_gone TYPE ty_t_index.
    DATA lv_from TYPE i.
    DATA lv_new  TYPE string.

    " the other forms of the old image in the extensions of the picture: the SVG
    " Word shows in place of the PNG, the original of an artistic effect
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
    DATA ls_node LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp159> LIKE LINE OF lt_node.
      DATA temp160 LIKE sy-tabix.
    DATA lv_xml TYPE string.
    DATA temp161 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp161.
      DATA lv_tag TYPE string.
        DATA lv_r TYPE string.
        DATA temp179 TYPE string_table.
        DATA temp162 LIKE temp179.
        DATA lv_name LIKE LINE OF temp162.
          DATA lv_found TYPE i.
          DATA lv_at LIKE lv_found.
    lt_node = nodes( drawing ).
    LOOP AT lt_node INTO ls_node
         WHERE name CP `*:extLst` AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close AND parent > 0.
      temp160 = sy-tabix.
      READ TABLE lt_node INDEX ls_node-parent ASSIGNING <temp159>.
      sy-tabix = temp160.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      IF <temp159>-name CP `*:blip`.
        INSERT sy-tabix INTO TABLE lt_gone.
      ENDIF.
    ENDLOOP.
    lv_xml = without( xml      = drawing
                            nodes    = lt_node
                            elements = lt_gone ).

    temp161 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ).
    LOOP AT temp161 INTO ls_tag
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      lv_tag = substring( val = lv_xml
                                off = ls_tag-offset
                                len = ls_tag-length ).
      lv_new = lv_tag.
      IF ls_tag-name CP `*:blip`.
        lv_r = `r:`.
        CLEAR temp179.
        INSERT `:embed` INTO TABLE temp179.
        INSERT `:link` INTO TABLE temp179.
        temp162 = temp179.
        LOOP AT temp162 INTO lv_name.
          lv_found = find( val = lv_tag
                                 sub = |{ lv_name }=| ).
          IF lv_found < 0.
            CONTINUE.
          ENDIF.
          " the prefix of the relationships, as the picture writes it
          lv_at = lv_found.
          WHILE lv_at > 0 AND substring( val = lv_tag
                                         off = lv_at - 1
                                         len = 1 ) CN | \t\r\n|.
            lv_at = lv_at - 1.
          ENDWHILE.
          lv_r = substring( val = lv_tag
                            off = lv_at
                            len = lv_found + 1 - lv_at ).
          lv_new = cut_attr( tag  = lv_new
                             name = lv_r && substring( val = lv_name
                                                       off = 1 ) ).
        ENDLOOP.
        lv_new = |<{ ls_tag-name } { lv_r }embed="{ id }"|
              && substring( val = lv_new
                            off = strlen( ls_tag-name ) + 1 ).
      ELSEIF ls_tag-name = `docPr` OR ls_tag-name CP `*:docPr` OR ls_tag-name CP `*:cNvPr`.
        IF condense( zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = `descr` ) ) = placeholder.
          lv_new = set_attr( tag   = lv_tag
                             name  = `descr`
                             value = `` ).
        ENDIF.
      ENDIF.
      IF lv_new <> lv_tag.
        result = result && substring( val = lv_xml
                                      off = lv_from
                                      len = ls_tag-offset - lv_from ) && lv_new.
        lv_from = ls_tag-offset + ls_tag-length.
      ENDIF.
    ENDLOOP.
    result = result && substring( val = lv_xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD without.

    DATA lv_from TYPE i.

    DATA lv_element LIKE LINE OF elements.
      DATA ls_open LIKE LINE OF nodes.
      FIELD-SYMBOLS <temp181> LIKE LINE OF nodes.
      DATA temp182 LIKE sy-tabix.
      DATA ls_end LIKE ls_open.
        FIELD-SYMBOLS <temp163> LIKE LINE OF nodes.
        DATA temp164 LIKE sy-tabix.
    LOOP AT elements INTO lv_element.
      temp182 = sy-tabix.
      READ TABLE nodes INDEX lv_element ASSIGNING <temp181>.
      sy-tabix = temp182.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_open = <temp181>.
      IF ls_open-offset < lv_from.
        " it goes with the element around it
        CONTINUE.
      ENDIF.
      ls_end = ls_open.
      IF ls_open-match > 0.
        temp164 = sy-tabix.
        READ TABLE nodes INDEX ls_open-match ASSIGNING <temp163>.
        sy-tabix = temp164.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_end = <temp163>.
      ENDIF.
      result = result && substring( val = xml
                                    off = lv_from
                                    len = ls_open-offset - lv_from ).
      lv_from = ls_end-offset + ls_end-length.
    ENDLOOP.
    result = result && substring( val = xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD cut_attr.
    DATA lv_tag TYPE string.
    DATA temp183 TYPE string_table.
    DATA temp165 LIKE temp183.
    DATA lv_quote LIKE LINE OF temp165.
      DATA lv_at TYPE i.
      DATA lv_end TYPE i.

    result = tag.
    " any white space may stand before the name
    lv_tag = translate( val  = tag
                              from = |\t\r\n|
                              to   = `   ` ).
    CLEAR temp183.
    INSERT `"` INTO TABLE temp183.
    INSERT `'` INTO TABLE temp183.
    temp165 = temp183.
    LOOP AT temp165 INTO lv_quote.
      lv_at = find( val = lv_tag
                          sub = | { name }={ lv_quote }| ).
      IF lv_at < 0.
        CONTINUE.
      ENDIF.
      lv_end = find( val = tag
                           sub = lv_quote
                           off = lv_at + strlen( name ) + 3 ).
      IF lv_end >= 0.
        result = substring( val = tag
                            len = lv_at ) && substring( val = tag
                                                        off = lv_end + 1 ).
      ENDIF.
      RETURN.
    ENDLOOP.

  ENDMETHOD.

  METHOD unbind.

    DATA lt_control TYPE ty_t_index.
    DATA lt_gone    TYPE ty_t_index.
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
    DATA ls_node LIKE LINE OF lt_node.
        DATA lv_start TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-offset.
        DATA lv_text TYPE string.
        FIELD-SYMBOLS <temp185> LIKE LINE OF lt_node.
        DATA temp186 LIKE sy-tabix.
      DATA lv_parent LIKE ls_node-parent.
        DATA temp166 LIKE sy-subrc.
        DATA temp167 LIKE sy-tabix.
        FIELD-SYMBOLS <temp187> LIKE LINE OF lt_node.
        DATA temp188 LIKE sy-tabix.
        FIELD-SYMBOLS <temp168> LIKE LINE OF lt_node.
        DATA temp169 LIKE sy-tabix.
      DATA lv_index LIKE sy-tabix.
      DATA lv_control TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-parent.
      FIELD-SYMBOLS <temp189> LIKE LINE OF lt_node.
      DATA temp190 LIKE sy-tabix.
      DATA temp170 LIKE sy-subrc.
      DATA temp171 LIKE sy-tabix.

    result = xml.
    IF find( val = xml
             sub = `ataBinding` ) < 0 AND find( val = xml
                                                sub = `showingPlcHdr` ) < 0.
      RETURN.
    ENDIF.

    " the content controls around a text or a picture with a placeholder
    lt_node = nodes( xml ).
    LOOP AT lt_node INTO ls_node WHERE kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
      IF ls_node-name = |{ prefix }t| AND ls_node-match > 0.
        lv_start = ls_node-offset + ls_node-length.
        temp186 = sy-tabix.
        READ TABLE lt_node INDEX ls_node-match ASSIGNING <temp185>.
        sy-tabix = temp186.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_text = substring( val = xml
                                   off = lv_start
                                   len = <temp185>-offset - lv_start ).
      ELSEIF ls_node-name = `docPr` OR ls_node-name CP `*:docPr`.
        lv_text = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = xml
                                                                         off = ls_node-offset
                                                                         len = ls_node-length )
                                                       name = `descr` ).
      ELSE.
        CONTINUE.
      ENDIF.
      IF has_placeholder( lv_text ) = abap_false.
        CONTINUE.
      ENDIF.
      lv_parent = ls_node-parent.
      WHILE lv_parent > 0.
        temp167 = sy-tabix.
        READ TABLE lt_control WITH KEY table_line = lv_parent TRANSPORTING NO FIELDS.
        temp166 = sy-subrc.
        sy-tabix = temp167.
        temp188 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp187>.
        sy-tabix = temp188.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        IF <temp187>-name = |{ prefix }sdt| AND NOT temp166 = 0.
          INSERT lv_parent INTO TABLE lt_control.
        ENDIF.
        temp169 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp168>.
        sy-tabix = temp169.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_parent = <temp168>-parent.
      ENDWHILE.
    ENDLOOP.
    LOOP AT lt_node INTO ls_node
         WHERE ( name CP `*:dataBinding` OR name = |{ prefix }showingPlcHdr| )
           AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close AND parent > 0.
      lv_index = sy-tabix.
      " its place: w:sdt/w:sdtPr
      temp190 = sy-tabix.
      READ TABLE lt_node INDEX ls_node-parent ASSIGNING <temp189>.
      sy-tabix = temp190.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      lv_control = <temp189>-parent.
      temp171 = sy-tabix.
      READ TABLE lt_control WITH KEY table_line = lv_control TRANSPORTING NO FIELDS.
      temp170 = sy-subrc.
      sy-tabix = temp171.
      IF temp170 = 0.
        INSERT lv_index INTO TABLE lt_gone.
      ENDIF.
    ENDLOOP.
    result = without( xml      = xml
                      nodes    = lt_node
                      elements = lt_gone ).

  ENDMETHOD.

  METHOD has_placeholder.

    DATA lv_at TYPE i.
      DATA lv_open TYPE i.
      DATA lv_close TYPE i.
    lv_at = 0.
    DO.
      lv_open = find( val = text
                            sub = `{`
                            off = lv_at ).
      IF lv_open < 0.
        RETURN.
      ENDIF.
      lv_close = find( val = text
                             sub = `}`
                             off = lv_open ).
      IF lv_close < 0.
        RETURN.
      ENDIF.
      IF is_placeholder( substring( val = text
                                    off = lv_open
                                    len = lv_close - lv_open + 1 ) ) = abap_true.
        result = abap_true.
        RETURN.
      ENDIF.
      lv_at = lv_open + 1.
    ENDDO.

  ENDMETHOD.

  METHOD add_image.

    DATA lv_number TYPE i.
    DATA lv_name   TYPE string.

    DATA lv_type TYPE string.
    DATA temp172 TYPE string.
    DATA lv_extension LIKE temp172.
    DATA lv_slash TYPE i.
    DATA temp173 TYPE string.
    DATA lv_folder LIKE temp173.
    lv_type = image_type( content ).
    IF lv_type IS INITIAL OR mo_pkg IS NOT BOUND.
      RETURN.
    ENDIF.
    IF lv_type = `image/png`.
      temp172 = `png`.
    ELSE.
      temp172 = `jpeg`.
    ENDIF.
    lv_extension = temp172.
    " beside the part, under media/, a name the package does not have yet
    lv_slash = find( val = mv_part
                           sub = `/`
                           occ = -1 ).
    IF lv_slash >= 0.
      temp173 = substring( val = mv_part
len = lv_slash + 1 ).
    ELSE.
      CLEAR temp173.
    ENDIF.
    lv_folder = temp173.
    DO.
      lv_number = lv_number + 1.
      lv_name = |media/image_filled{ lv_number }.{ lv_extension }|.
      IF mo_pkg->has( lv_folder && lv_name ) = abap_false.
        EXIT.
      ENDIF.
    ENDDO.
    mo_pkg->add( name         = lv_folder && lv_name
                 content      = content
                 content_type = lv_type ).
    result = mo_pkg->add_rel( part   = mv_part
                              type   = cs_rel-image
                              target = lv_name ).

  ENDMETHOD.

  METHOD image_type.

    CONSTANTS lc_png TYPE x LENGTH 8 VALUE '89504E470D0A1A0A'.
    CONSTANTS lc_jpeg TYPE x LENGTH 3 VALUE 'FFD8FF'.

    IF xstrlen( content ) >= 8 AND content(8) = lc_png.
      result = `image/png`.
    ELSEIF xstrlen( content ) >= 3 AND content(3) = lc_jpeg.
      result = `image/jpeg`.
    ENDIF.

  ENDMETHOD.

  METHOD values.

    DATA lv_from    TYPE i.
    DATA lv_text    TYPE string.
    DATA lv_changed TYPE abap_bool.

    " the pictures first: their alternative text is no text of a w:t
    DATA lv_xml TYPE string.
    DATA lv_t TYPE string.
    DATA lv_close TYPE string.
    DATA temp174 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp174.
      DATA lv_start TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_tag-offset.
      DATA lv_end TYPE i.
    lv_xml = images( xml      = xml
                           prefix   = prefix
                           contexts = contexts ).
    lv_t = |{ prefix }t|.
    lv_close = |</{ lv_t }>|.
    temp174 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ).
    LOOP AT temp174 INTO ls_tag
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND name = lv_t.
      IF ls_tag-offset < lv_from.
        CONTINUE.
      ENDIF.
      " a w:t holds text only: its end is the next close tag
      lv_start = ls_tag-offset + ls_tag-length.
      lv_end = find( val = lv_xml
                           sub = lv_close
                           off = lv_start ).
      IF lv_end < 0.
        CONTINUE.
      ENDIF.
      text_values( EXPORTING text     = substring( val = lv_xml
                                                   off = lv_start
                                                   len = lv_end - lv_start )
                             prefix   = prefix
                             contexts = contexts
                   IMPORTING result   = lv_text
                             changed  = lv_changed ).
      IF lv_changed = abap_false.
        CONTINUE.
      ENDIF.
      result = result && substring( val = lv_xml
                                    off = lv_from
                                    len = ls_tag-offset - lv_from )
            && preserve( substring( val = lv_xml
                                    off = ls_tag-offset
                                    len = ls_tag-length ) )
            && lv_text.
      lv_from = lv_end.
    ENDLOOP.
    result = result && substring( val = lv_xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD text_values.

    DATA lv_value TYPE string.
    DATA lv_found TYPE abap_bool.
    DATA lv_from  TYPE i.
    DATA lv_at TYPE i.
      DATA lv_open TYPE i.
      DATA lv_close TYPE i.
      DATA lv_placeholder TYPE string.

    CLEAR result.
    changed = abap_false.
    lv_at = 0.
    DO.
      lv_open = find( val = text
                            sub = `{`
                            off = lv_at ).
      IF lv_open < 0.
        EXIT.
      ENDIF.
      lv_close = find( val = text
                             sub = `}`
                             off = lv_open ).
      IF lv_close < 0.
        EXIT.
      ENDIF.
      lv_placeholder = substring( val = text
                                        off = lv_open
                                        len = lv_close - lv_open + 1 ).
      IF is_placeholder( lv_placeholder ) = abap_false.
        lv_at = lv_open + 1.
        CONTINUE.
      ENDIF.
      " a marker that reaches the values had no end, no data or no shape
      IF lv_placeholder+1(1) CA `#?!/`.
        report( lv_placeholder ).
        lv_at = lv_close + 1.
        CONTINUE.
      ENDIF.
      value( EXPORTING name     = substring( val = lv_placeholder
                                             off = 1
                                             len = strlen( lv_placeholder ) - 2 )
                       contexts = contexts
             IMPORTING text     = lv_value
                       found    = lv_found ).
      IF lv_found = abap_true.
        result = result && substring( val = text
                                      off = lv_from
                                      len = lv_open - lv_from )
              && as_text( val    = lv_value
                          prefix = prefix ).
        lv_from = lv_close + 1.
        changed = abap_true.
      ELSE.
        report( lv_placeholder ).
      ENDIF.
      lv_at = lv_close + 1.
    ENDDO.
    result = result && substring( val = text
                                  off = lv_from ).

  ENDMETHOD.

  METHOD value.

    DATA lv_path     TYPE string.
    DATA lv_format   TYPE string.
    DATA lv_option   TYPE string.
    DATA lv_date     TYPE d.
    DATA lv_time     TYPE t.
    DATA lv_decimals TYPE i.

    FIELD-SYMBOLS <node> TYPE any.
    DATA lr_value TYPE REF TO data.
    DATA lv_kind TYPE string.
    DATA lv_shown TYPE string.
    DATA temp1 TYPE string.
        DATA lv_currency TYPE string.
        DATA lv_unit TYPE string.

    CLEAR text.
    found = abap_false.
    SPLIT name AT `:` INTO lv_path lv_format lv_option.

    lr_value = lookup( path     = lv_path
                             contexts = contexts ).
    IF lr_value IS NOT BOUND.
      RETURN.
    ENDIF.

    ASSIGN lr_value->* TO <node>.
    " a structure, a table or a reference is no text
    lv_kind = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <node> ).
    IF lv_kind = `u` OR lv_kind = `v` OR lv_kind = `h` OR lv_kind = `l` OR lv_kind = `r`.
      RETURN.
    ENDIF.

    lv_option = condense( lv_option ).
    lv_shown = condense( |{ <node> }| ).
    temp1 = to_lower( condense( lv_format ) ).
    CASE temp1.

      WHEN ``.
        text = |{ <node> }|.

      WHEN `date`.
        " a date in a text or a number field is a date all the same, if it is
        " one: eight digits
        IF lv_kind = `D`.
          lv_date = <node>.
        ELSE.
          " a text without a date is as empty as a date field without one: moved
          " into a date it is eight blanks, and that is not the initial date
          IF lv_shown IS INITIAL.
            found = abap_true.
            RETURN.
          ENDIF.
          " by way of its text: a number moved into a date is a count of days
          IF <node> IS NOT INITIAL.
            IF is_digits( val = <node>
                          len = 8 ) = abap_false.
              RETURN.
            ENDIF.
            lv_date = lv_shown.
          ENDIF.
        ENDIF.
        text = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_date ).

      WHEN `time`.
        IF lv_kind = `T`.
          lv_time = <node>.
        ELSE.
          " a text without a time is empty, as one without a date is
          IF lv_shown IS INITIAL.
            found = abap_true.
            RETURN.
          ENDIF.
          IF is_digits( val = <node>
                        len = 6 ) = abap_false.
            RETURN.
          ENDIF.
          " by way of its text: a number moved into a time is a count of seconds
          lv_time = lv_shown.
        ENDIF.
        text = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_time ).

      WHEN `number`.
        lv_decimals = -1.
        IF lv_option IS NOT INITIAL.
          IF lv_option CN `0123456789` OR strlen( lv_option ) > 2.
            RETURN.
          ENDIF.
          lv_decimals = lv_option.
        ENDIF.
        text = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = <node>
                                                                     decimals = lv_decimals ).

      WHEN `amount`.
        lv_currency = option_value( option   = lv_option
                                          contexts = contexts ).
        text = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = <node>
                                                                     currency = lv_currency ).
        IF lv_currency IS NOT INITIAL AND text IS NOT INITIAL.
          text = |{ text } { lv_currency }|.
        ENDIF.

      WHEN `quantity`.
        lv_unit = option_value( option   = lv_option
                                      contexts = contexts ).
        text = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val  = <node>
                                                                     unit = lv_unit ).
        IF lv_unit IS NOT INITIAL AND text IS NOT INITIAL.
          text = |{ text } { lv_unit }|.
        ENDIF.

      WHEN OTHERS.
        " a format this class does not know: the placeholder stays
        RETURN.

    ENDCASE.
    found = abap_true.

  ENDMETHOD.

  METHOD option_value.

    DATA lv_found TYPE abap_bool.

    IF option IS INITIAL.
      RETURN.
    ENDIF.
    value( EXPORTING name     = option
                     contexts = contexts
           IMPORTING text     = result
                     found    = lv_found ).
    IF lv_found = abap_false.
      result = option.
    ENDIF.
    result = condense( result ).

  ENDMETHOD.

  METHOD is_digits.

    DATA lv_text TYPE string.
    DATA temp11 TYPE xsdboolean.
    lv_text = condense( |{ val }| ).
    temp11 = boolc( strlen( lv_text ) = len AND lv_text CO `0123456789` ).
    result = temp11.

  ENDMETHOD.

  METHOD component.

    FIELD-SYMBOLS <node> TYPE any.

    DATA lv_path TYPE string.
    TYPES temp7 TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
DATA lt_part TYPE temp7.
    DATA lv_part LIKE LINE OF lt_part.
    lv_path = to_upper( condense( path ) ).
    IF lv_path IS INITIAL.
      RETURN.
    ENDIF.
    SPLIT lv_path AT `-` INTO TABLE lt_part.

    ASSIGN data TO <node>.
    LOOP AT lt_part INTO lv_part.
      result = component_of( node = <node>
                             name = lv_part ).
      IF result IS NOT BOUND.
        RETURN.
      ENDIF.
      ASSIGN result->* TO <node>.
    ENDLOOP.

  ENDMETHOD.

  METHOD component_of.

    DATA lo_object TYPE REF TO object.

    FIELD-SYMBOLS <component> TYPE any.
    DATA lv_kind TYPE string.
        DATA temp175 TYPE abap_attrdescr_tab.
        FIELD-SYMBOLS <attribute> LIKE LINE OF temp175.

    IF name IS INITIAL.
      RETURN.
    ENDIF.
    lv_kind = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( node ).
    CASE lv_kind.

      WHEN `u` OR `v`.
        ASSIGN COMPONENT name OF STRUCTURE node TO <component>.

      WHEN `r`.
        " a public attribute of an object: what a class keeps to itself is
        " no part of what a template may show
        TRY.
            lo_object ?= node.
          CATCH cx_sy_move_cast_error.
            RETURN.
        ENDTRY.
        IF lo_object IS NOT BOUND.
          RETURN.
        ENDIF.
        temp175 = zabapdoc_cl_adoc_docx_context=>rtti_get_t_attri_by_oref( lo_object ).
        LOOP AT temp175 ASSIGNING <attribute>
             WHERE name = name.
          IF <attribute>-visibility = zabapdoc_cl_adoc_docx_context=>cv_objectdescr_public
              AND <attribute>-is_class = abap_false AND <attribute>-is_constant = abap_false.
            ASSIGN lo_object->(name) TO <component>.
          ENDIF.
        ENDLOOP.

      WHEN OTHERS.
        " a row that is a value itself: a table of texts, of numbers
        IF name = `TABLE_LINE` AND lv_kind <> `h` AND lv_kind <> `l`.
          CREATE DATA result LIKE node.
          ASSIGN result->* TO <component>.
          <component> = node.
          RETURN.
        ENDIF.

    ENDCASE.

    IF <component> IS ASSIGNED.
      GET REFERENCE OF <component> INTO result.
    ENDIF.

  ENDMETHOD.

  METHOD as_text.

    DATA lv_text TYPE string.
    TYPES temp8 TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
DATA lt_line TYPE temp8.
    DATA lv_line LIKE LINE OF lt_line.
    lv_text = replace( val  = val
                             sub  = |\r\n|
                             with = |\n|
                             occ  = 0 ).
    lv_text = replace( val  = lv_text
                       sub  = |\r|
                       with = |\n|
                       occ  = 0 ).
    SPLIT lv_text AT |\n| INTO TABLE lt_line.
    LOOP AT lt_line INTO lv_line.
      IF sy-tabix > 1.
        result = |{ result }</{ prefix }t><{ prefix }br/><{ prefix }t xml:space="preserve">|.
      ENDIF.
      result = result && zabapdoc_cl_adoc_docx_context=>c_escape_xml( lv_line ).
    ENDLOOP.
    " SPLIT leaves out an empty last line: a break at the end is a break all the same
    IF strlen( lv_text ) > 0 AND substring( val = lv_text
                                            off = strlen( lv_text ) - 1 ) = |\n|.
      result = |{ result }</{ prefix }t><{ prefix }br/><{ prefix }t xml:space="preserve">|.
    ENDIF.
    " a tab is an element of its own; as a character it is a white space like others
    result = replace( val  = result
                      sub  = `&#x9;`
                      with = |</{ prefix }t><{ prefix }tab/><{ prefix }t xml:space="preserve">|
                      occ  = 0 ).

  ENDMETHOD.

  METHOD join.

    DATA lv_depth TYPE i.
    DATA lv_start TYPE i.
    DATA lv_from  TYPE i.
    DATA lv_next  TYPE string.

    DATA lv_prefix TYPE string.
    DATA lv_p TYPE string.
    DATA temp176 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp176.
        DATA lv_end TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_tag-offset.
        DATA lv_piece TYPE string.
    lv_prefix = prefix( xml ).

    " paragraph by paragraph first: runs join with their siblings, and those
    " stand in one paragraph - a part of many placeholders is then not read
    " anew for each of them. The paragraph of a text box goes with the one
    " around it
    lv_p = |{ lv_prefix }p|.
    temp176 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( xml ).
    LOOP AT temp176 INTO ls_tag WHERE name = lv_p.
      IF ls_tag-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        IF lv_depth = 0.
          lv_start = ls_tag-offset.
        ENDIF.
        lv_depth = lv_depth + 1.
      ELSEIF ls_tag-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-close AND lv_depth > 0.
        lv_depth = lv_depth - 1.
        IF lv_depth > 0.
          CONTINUE.
        ENDIF.
        lv_end = ls_tag-offset + ls_tag-length.
        lv_piece = substring( val = xml
                                    off = lv_start
                                    len = lv_end - lv_start ).
        IF find( val = lv_piece
                 sub = `{` ) < 0.
          CONTINUE.
        ENDIF.
        " one placeholder at a time: each join removes a run at least
        DO.
          lv_next = join_one( xml    = lv_piece
                              prefix = lv_prefix ).
          IF lv_next = lv_piece.
            EXIT.
          ENDIF.
          lv_piece = lv_next.
        ENDDO.
        result = result && substring( val = xml
                                      off = lv_from
                                      len = lv_start - lv_from ) && lv_piece.
        lv_from = lv_end.
      ENDIF.
    ENDLOOP.
    result = result && substring( val = xml
                                  off = lv_from ).

    " then the part as a whole, for runs that stand in no paragraph
    DO.
      lv_next = join_one( xml    = result
                          prefix = lv_prefix ).
      IF lv_next = result.
        RETURN.
      ENDIF.
      result = lv_next.
    ENDDO.

  ENDMETHOD.

  METHOD join_one.

    DATA lt_chain TYPE ty_t_text_run.
    DATA ls_run   TYPE ty_s_text_run.
    DATA lv_text  TYPE abap_bool.
    DATA lv_all   TYPE string.
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
    DATA lv_r TYPE string.
    DATA lv_proof TYPE string.
    DATA ls_parent LIKE LINE OF lt_node.
      DATA lv_parent LIKE sy-tabix.
      DATA lv_index TYPE i.
      DATA temp177 TYPE i.
      DATA lv_end LIKE temp177.
        DATA temp178 TYPE ty_s_node.
        DATA ls_child LIKE temp178.
          FIELD-SYMBOLS <temp179> LIKE LINE OF lt_node.
          DATA temp180 LIKE sy-tabix.
        DATA lv_breaks LIKE abap_true.
          DATA lv_from TYPE i.
            DATA lv_open TYPE i.
            DATA lv_close TYPE i.
            DATA lv_candidate TYPE string.
            DATA lv_first TYPE i.
            DATA lv_last TYPE i.
            DATA lv_at TYPE i.
              DATA lv_run_end TYPE i.
            DATA ls_first LIKE LINE OF lt_chain.
            FIELD-SYMBOLS <temp191> LIKE LINE OF lt_chain.
            DATA temp192 LIKE sy-tabix.
            DATA ls_last LIKE LINE OF lt_chain.
            FIELD-SYMBOLS <temp193> LIKE LINE OF lt_chain.
            DATA temp194 LIKE sy-tabix.
            DATA lv_start_of_last TYPE i.
            DATA lv_start_of_first TYPE i.
            DATA lv_new_first TYPE string.
            DATA lv_rest_of_last TYPE string.
            DATA ls_t_open LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp195> LIKE LINE OF lt_node.
            DATA temp196 LIKE sy-tabix.
            DATA ls_t_close LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp197> LIKE LINE OF lt_node.
            DATA temp198 LIKE sy-tabix.
            DATA ls_last_run LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp199> LIKE LINE OF lt_node.
            DATA temp200 LIKE sy-tabix.
            DATA ls_last_end LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp201> LIKE LINE OF lt_node.
            DATA temp202 LIKE sy-tabix.
            DATA lv_tail TYPE string.
              DATA ls_last_t_open LIKE LINE OF lt_node.
              FIELD-SYMBOLS <temp203> LIKE LINE OF lt_node.
              DATA temp204 LIKE sy-tabix.
              DATA ls_last_t_close LIKE LINE OF lt_node.
              FIELD-SYMBOLS <temp205> LIKE LINE OF lt_node.
              DATA temp206 LIKE sy-tabix.
            DATA ls_first_end LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp207> LIKE LINE OF lt_node.
            DATA temp208 LIKE sy-tabix.
            FIELD-SYMBOLS <temp17> LIKE LINE OF lt_node.
            DATA temp18 LIKE sy-tabix.

    result = xml.
    lt_node = nodes( xml ).
    lv_r = |{ prefix }r|.
    lv_proof = |{ prefix }proofErr|.

    LOOP AT lt_node INTO ls_parent WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      lv_parent = sy-tabix.
      " the children of the element: chains of runs of text with nothing
      " but proofing marks and marks of places between them
      CLEAR lt_chain.
      lv_index = lv_parent + 1.
      IF ls_parent-match > 0.
        temp177 = ls_parent-match.
      ELSE.
        temp177 = lines( lt_node ) + 1.
      ENDIF.
      lv_end = temp177.
      WHILE lv_index <= lv_end.
        CLEAR temp178.
        ls_child = temp178.
        IF lv_index < lv_end.
          temp180 = sy-tabix.
          READ TABLE lt_node INDEX lv_index ASSIGNING <temp179>.
          sy-tabix = temp180.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          ls_child = <temp179>.
        ENDIF.
        lv_breaks = abap_true.
        IF lv_index < lv_end AND ls_child-name = lv_r AND ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
          text_run( EXPORTING xml     = xml
                              nodes   = lt_node
                              run     = lv_index
                              prefix  = prefix
                    IMPORTING result  = ls_run
                              is_text = lv_text ).
          IF lv_text = abap_true.
            INSERT ls_run INTO TABLE lt_chain.
            lv_breaks = abap_false.
          ENDIF.
        ELSEIF lv_index < lv_end AND ( ls_child-name = lv_proof
            OR is_mark( node   = ls_child
                        prefix = prefix ) = abap_true ).
          lv_breaks = abap_false.
        ENDIF.

        IF lv_breaks = abap_true AND lines( lt_chain ) > 1.
          " a placeholder that starts in one run of the chain and ends in another
          lv_all = ``.
          LOOP AT lt_chain INTO ls_run.
            lv_all = lv_all && ls_run-text.
          ENDLOOP.
          lv_from = 0.
          DO.
            lv_open = find( val = lv_all
                                  sub = `{`
                                  off = lv_from ).
            IF lv_open < 0.
              EXIT.
            ENDIF.
            lv_close = find( val = lv_all
                                   sub = `}`
                                   off = lv_open ).
            IF lv_close < 0.
              EXIT.
            ENDIF.
            lv_candidate = substring( val = lv_all
                                            off = lv_open
                                            len = lv_close - lv_open + 1 ).
            IF is_placeholder( lv_candidate ) = abap_false.
              lv_from = lv_open + 1.
              CONTINUE.
            ENDIF.
            " the runs of its first and its last character
            lv_first = 0.
            lv_last = 0.
            lv_at = 0.
            LOOP AT lt_chain INTO ls_run.
              lv_run_end = lv_at + strlen( ls_run-text ).
              IF lv_first = 0 AND lv_open < lv_run_end.
                lv_first = sy-tabix.
              ENDIF.
              IF lv_last = 0 AND lv_close < lv_run_end.
                lv_last = sy-tabix.
              ENDIF.
              lv_at = lv_run_end.
            ENDLOOP.
            IF lv_first = lv_last.
              lv_from = lv_close + 1.
              CONTINUE.
            ENDIF.

            " the text of the placeholder into the first run; the rest of the
            " last run stays in it; the runs between and the proofing marks go,
            " a bookmark or a comment that starts or ends there does so behind it
            temp192 = sy-tabix.
            READ TABLE lt_chain INDEX lv_first ASSIGNING <temp191>.
            sy-tabix = temp192.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_first = <temp191>.
            temp194 = sy-tabix.
            READ TABLE lt_chain INDEX lv_last ASSIGNING <temp193>.
            sy-tabix = temp194.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_last = <temp193>.
            lv_start_of_last = 0.
            LOOP AT lt_chain INTO ls_run TO lv_last - 1.
              lv_start_of_last = lv_start_of_last + strlen( ls_run-text ).
            ENDLOOP.
            lv_start_of_first = 0.
            LOOP AT lt_chain INTO ls_run TO lv_first - 1.
              lv_start_of_first = lv_start_of_first + strlen( ls_run-text ).
            ENDLOOP.
            lv_new_first = substring( val = lv_all
                                            off = lv_start_of_first
                                            len = lv_close + 1 - lv_start_of_first ).
            lv_rest_of_last = substring( val = lv_all
                                               off = lv_close + 1
                                               len = lv_start_of_last + strlen( ls_last-text ) - lv_close - 1 ).

            temp196 = sy-tabix.
            READ TABLE lt_node INDEX ls_first-t_open ASSIGNING <temp195>.
            sy-tabix = temp196.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_t_open = <temp195>.
            temp198 = sy-tabix.
            READ TABLE lt_node INDEX ls_first-t_close ASSIGNING <temp197>.
            sy-tabix = temp198.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_t_close = <temp197>.
            temp200 = sy-tabix.
            READ TABLE lt_node INDEX ls_last-run ASSIGNING <temp199>.
            sy-tabix = temp200.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_last_run = <temp199>.
            temp202 = sy-tabix.
            READ TABLE lt_node INDEX ls_last_run-match ASSIGNING <temp201>.
            sy-tabix = temp202.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_last_end = <temp201>.
            " what stands behind the first run up to the end of the last one
            lv_tail = marks( xml    = xml
                                   prefix = prefix
                                   nodes  = lt_node
                                   first  = ls_first-run
                                   last   = ls_last-run ).
            IF lv_rest_of_last IS NOT INITIAL.
              temp204 = sy-tabix.
              READ TABLE lt_node INDEX ls_last-t_open ASSIGNING <temp203>.
              sy-tabix = temp204.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              ls_last_t_open = <temp203>.
              temp206 = sy-tabix.
              READ TABLE lt_node INDEX ls_last-t_close ASSIGNING <temp205>.
              sy-tabix = temp206.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              ls_last_t_close = <temp205>.
              lv_tail = lv_tail
                     && substring( val = xml
                                   off = ls_last_run-offset
                                   len = ls_last_t_open-offset - ls_last_run-offset )
                     && preserve( substring( val = xml
                                             off = ls_last_t_open-offset
                                             len = ls_last_t_open-length ) )
                     && lv_rest_of_last
                     && substring( val = xml
                                   off = ls_last_t_close-offset
                                   len = ls_last_end-offset + ls_last_end-length - ls_last_t_close-offset ).
            ENDIF.
            temp208 = sy-tabix.
            temp18 = sy-tabix.
            READ TABLE lt_node INDEX ls_first-run ASSIGNING <temp17>.
            sy-tabix = temp18.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            READ TABLE lt_node INDEX <temp17>-match ASSIGNING <temp207>.
            sy-tabix = temp208.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_first_end = <temp207>.
            result = substring( val = xml
                                len = ls_t_open-offset )
                  && preserve( substring( val = xml
                                          off = ls_t_open-offset
                                          len = ls_t_open-length ) )
                  && lv_new_first
                  && substring( val = xml
                                off = ls_t_close-offset
                                len = ls_first_end-offset + ls_first_end-length - ls_t_close-offset )
                  && lv_tail
                  && substring( val = xml
                                off = ls_last_end-offset + ls_last_end-length ).
            RETURN.
          ENDDO.
        ENDIF.

        IF lv_breaks = abap_true.
          CLEAR lt_chain.
        ENDIF.
        " on to the next child: behind the end of this one
        IF lv_index < lv_end AND ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
          lv_index = ls_child-match + 1.
        ELSE.
          lv_index = lv_index + 1.
        ENDIF.
      ENDWHILE.
    ENDLOOP.

  ENDMETHOD.

  METHOD is_mark.

    DATA temp12 TYPE xsdboolean.
    temp12 = boolc( node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
AND ( node-name = |{ prefix }bookmarkStart| OR node-name = |{ prefix }bookmarkEnd|
OR node-name = |{ prefix }commentRangeStart| OR node-name = |{ prefix }commentRangeEnd| ) ).
    result = temp12.

  ENDMETHOD.

  METHOD marks.

    DATA ls_node LIKE LINE OF nodes.
    LOOP AT nodes INTO ls_node FROM first TO last.
      IF is_mark( node   = ls_node
                  prefix = prefix ) = abap_true.
        result = result && substring( val = xml
                                      off = ls_node-offset
                                      len = ls_node-length ).
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD text_run.

    DATA lv_count TYPE i.
    DATA ls_run LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp209> LIKE LINE OF nodes.
    DATA temp210 LIKE sy-tabix.
    DATA lv_index TYPE i.
      DATA ls_child LIKE LINE OF nodes.
      FIELD-SYMBOLS <temp211> LIKE LINE OF nodes.
      DATA temp212 LIKE sy-tabix.
        FIELD-SYMBOLS <temp181> LIKE LINE OF nodes.
        DATA temp182 LIKE sy-tabix.
      DATA temp183 TYPE i.
    DATA temp13 TYPE xsdboolean.

    CLEAR result.
    is_text = abap_false.
    temp210 = sy-tabix.
    READ TABLE nodes INDEX run ASSIGNING <temp209>.
    sy-tabix = temp210.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_run = <temp209>.
    IF ls_run-match = 0.
      RETURN.
    ENDIF.
    result-run = run.
    lv_index = run + 1.
    WHILE lv_index < ls_run-match.
      temp212 = sy-tabix.
      READ TABLE nodes INDEX lv_index ASSIGNING <temp211>.
      sy-tabix = temp212.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_child = <temp211>.
      IF ls_child-name = |{ prefix }t| AND ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_count = lv_count + 1.
        result-t_open = lv_index.
        result-t_close = ls_child-match.
        IF result-t_close = 0.
          RETURN.
        ENDIF.
        temp182 = sy-tabix.
        READ TABLE nodes INDEX result-t_close ASSIGNING <temp181>.
        sy-tabix = temp182.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        result-text = substring( val = xml
                                 off = ls_child-offset + ls_child-length
                                 len = <temp181>-offset - ls_child-offset - ls_child-length ).
      ELSEIF ls_child-name <> |{ prefix }rPr| AND ls_child-name <> |{ prefix }lastRenderedPageBreak|.
        " a tab, a break, a drawing, a field: no run of text
        RETURN.
      ENDIF.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
        temp183 = ls_child-match + 1.
      ELSE.
        temp183 = lv_index + 1.
      ENDIF.
      lv_index = temp183.
    ENDWHILE.
    temp13 = boolc( lv_count = 1 ).
    is_text = temp13.

  ENDMETHOD.

  METHOD preserve.
    DATA lv_at TYPE i.

    IF zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = tag
                                            name = `xml:space` ) = `preserve`.
      result = tag.
      RETURN.
    ENDIF.
    " behind the name of the tag
    lv_at = find_any_of( val = tag
                               sub = | \t\r\n/>| ).
    result = substring( val = tag
                        len = lv_at )
          && ` xml:space="preserve"`
          && substring( val = tag
                        off = lv_at ).

  ENDMETHOD.

  METHOD is_placeholder.

    CONSTANTS lc_first TYPE string VALUE `ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_`.
    CONSTANTS lc_name  TYPE string VALUE `ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_0123456789-`.
    CONSTANTS lc_format TYPE string VALUE `ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_0123456789-.:`.
    DATA lv_length TYPE i.
    DATA lv_inner TYPE string.
    DATA lv_colon TYPE i.
    DATA temp184 TYPE string.
    DATA lv_name LIKE temp184.
    DATA temp185 TYPE string.
    DATA lv_format LIKE temp185.

    result = abap_false.
    lv_length = strlen( val ).
    IF lv_length < 3 OR val(1) <> `{` OR substring( val = val
                                                    off = lv_length - 1 ) <> `}`.
      RETURN.
    ENDIF.
    lv_inner = substring( val = val
                                off = 1
                                len = lv_length - 2 ).
    IF lv_inner(1) CA `#?!/`.
      lv_inner = substring( val = lv_inner
                            off = 1 ).
    ENDIF.
    IF lv_inner IS INITIAL.
      RETURN.
    ENDIF.
    lv_colon = find( val = lv_inner
                           sub = `:` ).
    IF lv_colon < 0.
      temp184 = lv_inner.
    ELSE.
      temp184 = substring( val = lv_inner
len = lv_colon ).
    ENDIF.
    lv_name = temp184.
    IF lv_colon >= 0.
      temp185 = substring( val = lv_inner
off = lv_colon ).
    ELSE.
      CLEAR temp185.
    ENDIF.
    lv_format = temp185.
    IF lv_name IS INITIAL OR lv_name(1) CN lc_first OR lv_name CN lc_name.
      RETURN.
    ENDIF.
    IF lv_format IS NOT INITIAL AND lv_format CN lc_format.
      RETURN.
    ENDIF.
    result = abap_true.

  ENDMETHOD.

  METHOD nodes.

    result = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( xml ).

  ENDMETHOD.

  METHOD prefix.

    result = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = xml
                                                    namespace = ns_main
                                                    fallback  = `w:` ).

  ENDMETHOD.

ENDCLASS.
