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

    TYPES ty_t_index TYPE STANDARD TABLE OF i WITH EMPTY KEY.

    "! The data a name is looked up in, the innermost last
    TYPES ty_t_context TYPE STANDARD TABLE OF REF TO data WITH EMPTY KEY.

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
      ty_t_marker TYPE STANDARD TABLE OF ty_s_marker WITH EMPTY KEY.

    TYPES:
      "! A range of the XML: from its first character to behind its last
      BEGIN OF ty_s_range,
        from TYPE i,
        to   TYPE i,
      END OF ty_s_range,
      ty_t_range TYPE STANDARD TABLE OF ty_s_range WITH EMPTY KEY.

    TYPES:
      "! The XML of a part
      BEGIN OF ty_s_part_xml,
        name TYPE string,
        xml  TYPE string,
      END OF ty_s_part_xml,
      ty_t_part_xml TYPE STANDARD TABLE OF ty_s_part_xml WITH EMPTY KEY.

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
      ty_t_text_run TYPE STANDARD TABLE OF ty_s_text_run WITH EMPTY KEY.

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

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( template ).
    LOOP AT lo_pkg->rels( ) INTO DATA(ls_rel) WHERE type = cs_rel-office_document AND external = abap_false.
      lv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF lv_main IS INITIAL OR lo_pkg->has( lv_main ) = abap_false.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = COND #( WHEN is_strict( lo_pkg ) = abap_true
                        THEN `DOCX_TEMPLATE - a Strict Open XML document: save it as a Word document (*.docx)`
                        ELSE `DOCX_TEMPLATE - the package has no main document` ).
    ENDIF.

    " the main document and the parts of its text: headers, footers, notes
    DATA(lt_part) = VALUE string_table( ( lv_main ) ).
    LOOP AT lo_pkg->rels( lv_main ) INTO ls_rel
         WHERE external = abap_false
           AND ( type = cs_rel-header OR type = cs_rel-footer OR type = cs_rel-footnotes OR type = cs_rel-endnotes ).
      IF lo_pkg->has( ls_rel-part ) = abap_true AND NOT line_exists( lt_part[ table_line = ls_rel-part ] ).
        INSERT ls_rel-part INTO TABLE lt_part.
      ENDIF.
    ENDLOOP.

    result = NEW #( ).
    result->mo_pkg = lo_pkg.
    DATA(lt_context) = VALUE ty_t_context( ( REF #( data ) ) ).
    DATA(lt_filled) = VALUE ty_t_part_xml( ).
    LOOP AT lt_part INTO DATA(lv_part).
      result->mv_part = lv_part.
      INSERT VALUE #( name = lv_part
                      xml  = result->part( xml      = lo_pkg->get_text( lv_part )
                                           contexts = lt_context ) ) INTO TABLE lt_filled.
    ENDLOOP.
    renumber( CHANGING parts = lt_filled ).
    LOOP AT lt_filled INTO DATA(ls_filled).
      IF ls_filled-xml <> lo_pkg->get_text( ls_filled-name ).
        lo_pkg->set_text( name = ls_filled-name
                          text = ls_filled-xml ).
      ENDIF.
    ENDLOOP.
    " a template filled is a document: Word opens no DOCX that says it is a template
    DATA(lv_types) = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types ).
    DATA(lv_as_document) = replace( val  = lv_types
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

    DATA(lt_rel) = pkg->rels( ).
    result = xsdbool( line_exists( lt_rel[ type = `http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument` ] ) ).

  ENDMETHOD.

  METHOD document.

    result = mv_document.

  ENDMETHOD.

  METHOD missing.

    result = mt_missing.

  ENDMETHOD.

  METHOD report.

    IF NOT line_exists( mt_missing[ table_line = placeholder ] ).
      INSERT placeholder INTO TABLE mt_missing.
    ENDIF.

  ENDMETHOD.

  METHOD part.

    DATA(lv_prefix) = prefix( xml ).
    DATA(lv_joined) = join( xml ).
    DATA(lv_unbound) = unbind( xml    = lv_joined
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
    DATA lt_pending  TYPE STANDARD TABLE OF ty_s_pending WITH EMPTY KEY.
    DATA lv_max_draw TYPE i.
    DATA lv_max_id   TYPE i.
    DATA lv_number   TYPE i.
    DATA lv_value    TYPE string.
    DATA lv_from     TYPE i.

    " the highest ids in use
    LOOP AT parts INTO DATA(ls_part).
      DATA(lv_prefix) = prefix( ls_part-xml ).
      LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( ls_part-xml ) INTO DATA(ls_tag)
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        DATA(lv_tag) = substring( val = ls_part-xml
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
    LOOP AT parts ASSIGNING FIELD-SYMBOL(<part>).
      CLEAR lt_pending.
      lv_prefix = prefix( <part>-xml ).
      <part>-xml = pair_bookmarks( xml    = <part>-xml
                                   prefix = lv_prefix ).
      DATA(lv_result) = ``.
      lv_from = 0.
      LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( <part>-xml ) INTO ls_tag
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_tag = substring( val = <part>-xml
                            off = ls_tag-offset
                            len = ls_tag-length ).
        DATA(lv_new) = lv_tag.
        IF ls_tag-name = `docPr` OR ls_tag-name CP `*:docPr`.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = `id` ).
          IF line_exists( lt_drawing[ table_line = lv_value ] ).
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
          IF line_exists( lt_id[ table_line = lv_value ] ).
            lv_max_id = lv_max_id + 1.
            " its end follows with the old id
            INSERT VALUE #( old = lv_value
                            new = |{ lv_max_id }| ) INTO TABLE lt_pending.
            lv_value = |{ lv_max_id }|.
            lv_new = set_attr( tag   = lv_new
                               name  = |{ lv_prefix }id|
                               value = lv_value ).
          ENDIF.
          INSERT lv_value INTO TABLE lt_id.
          DATA(lv_name) = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                               name = |{ lv_prefix }name| ).
          IF lv_name IS NOT INITIAL AND line_exists( lt_name[ table_line = to_lower( lv_name ) ] ).
            " the number at its end, the name cut to the 40 characters Word takes
            lv_number = 1.
            DO.
              lv_number = lv_number + 1.
              DATA(lv_suffix) = |_{ lv_number }|.
              DATA(lv_base) = lv_name.
              IF strlen( lv_base ) + strlen( lv_suffix ) > 40.
                lv_base = substring( val = lv_base
                                     len = 40 - strlen( lv_suffix ) ).
              ENDIF.
              IF NOT line_exists( lt_name[ table_line = to_lower( lv_base && lv_suffix ) ] ).
                EXIT.
              ENDIF.
            ENDDO.
            lv_name = lv_base && lv_suffix.
            lv_new = set_attr( tag   = lv_new
                               name  = |{ lv_prefix }name|
                               value = zabapdoc_cl_adoc_docx_context=>c_escape_xml( lv_name ) ).
          ENDIF.
          INSERT to_lower( lv_name ) INTO TABLE lt_name.

        ELSEIF ls_tag-name = |{ lv_prefix }bookmarkEnd|.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = |{ lv_prefix }id| ).
          LOOP AT lt_pending INTO DATA(ls_pending) WHERE old = lv_value.
            DATA(lv_pending) = sy-tabix.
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

    DATA lt_mark TYPE STANDARD TABLE OF ty_s_mark WITH EMPTY KEY.
    DATA lt_use  TYPE STANDARD TABLE OF ty_s_use WITH EMPTY KEY.
    DATA lv_from TYPE i.
    DATA lv_drop TYPE abap_bool.

    FIELD-SYMBOLS <use> TYPE ty_s_use.

    LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( xml ) INTO DATA(ls_tag)
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
           AND ( name = |{ prefix }bookmarkStart| OR name = |{ prefix }bookmarkEnd| ).
      DATA(ls_mark) = VALUE ty_s_mark( id     = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = xml
                                                                                                       off = ls_tag-offset
                                                                                                       len = ls_tag-length )
                                                                                     name = |{ prefix }id| )
                                       start  = xsdbool( ls_tag-name = |{ prefix }bookmarkStart| )
                                       offset = ls_tag-offset
                                       length = ls_tag-length ).
      INSERT ls_mark INTO TABLE lt_mark.
      IF NOT line_exists( lt_use[ id = ls_mark-id ] ).
        INSERT VALUE #( id = ls_mark-id ) INTO TABLE lt_use.
      ENDIF.
      IF ls_mark-start = abap_false.
        ASSIGN lt_use[ id = ls_mark-id ] TO <use>.
        <use>-ends = <use>-ends + 1.
      ENDIF.
    ENDLOOP.

    LOOP AT lt_mark INTO ls_mark.
      ASSIGN lt_use[ id = ls_mark-id ] TO <use>.
      IF ls_mark-start = abap_true.
        " no end is left for it
        lv_drop = xsdbool( <use>-open > 0 AND <use>-ends <= <use>-open ).
        IF lv_drop = abap_false.
          <use>-open = <use>-open + 1.
        ENDIF.
      ELSE.
        " its bookmark is closed already
        lv_drop = xsdbool( <use>-open = 0 AND <use>-closed = abap_true ).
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

    result = tag.
    " any white space may stand before the name: a line feed in indented XML
    DATA(lv_tag) = translate( val  = tag
                              from = |\t\r\n|
                              to   = `   ` ).
    LOOP AT VALUE string_table( ( `"` ) ( `'` ) ) INTO DATA(lv_quote).
      DATA(lv_at) = find( val = lv_tag
                          sub = | { name }={ lv_quote }| ).
      IF lv_at < 0.
        CONTINUE.
      ENDIF.
      DATA(lv_start) = lv_at + strlen( name ) + 3.
      DATA(lv_end) = find( val = tag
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
    DATA(lv_index) = lines( contexts ).
    WHILE lv_index > 0.
      " in two steps: the downport makes READ TABLE ... ASSIGNING of
      " ASSIGN table[ i ]->*, which assigns the reference, not the data
      DATA(lr_context) = contexts[ lv_index ].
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
    LOOP AT block_ranges( xml    = xml
                          prefix = prefix ) INTO DATA(ls_range).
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
      DATA(lv_shift) = strlen( lv_xml ).
      LOOP AT lt_expanded INTO DATA(ls_done).
        INSERT VALUE #( from = ls_done-from + lv_shift
                        to   = ls_done-to + lv_shift ) INTO TABLE lt_done.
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

    DATA(lt_node) = nodes( xml ).
    DATA(lt_marker) = markers( xml    = xml
                               prefix = prefix
                               nodes  = lt_node ).
    LOOP AT lt_marker INTO DATA(ls_start) WHERE kind <> `/`.
      DATA(ls_end) = end_marker( markers = lt_marker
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
      IF lt_node[ lv_first ]-parent <> lt_node[ lv_last ]-parent AND ls_start-tr <> 0 AND ls_end-tr <> 0.
        lv_first = ls_start-tr.
        lv_last = ls_end-tr.
      ENDIF.
      " markers with different parents enclose no block
      IF lt_node[ lv_first ]-parent <> lt_node[ lv_last ]-parent
          OR lt_node[ lv_first ]-match = 0 OR lt_node[ lv_last ]-match = 0.
        CONTINUE.
      ENDIF.
      DATA(ls_close) = lt_node[ lt_node[ lv_last ]-match ].
      INSERT VALUE #( from = lt_node[ lv_first ]-offset
                      to   = ls_close-offset + ls_close-length ) INTO TABLE lt_range.
    ENDLOOP.

    " those that overlap are one: a block in a row that is a block itself
    SORT lt_range BY from.
    LOOP AT lt_range INTO DATA(ls_next).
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

    DATA(lv_name) = markers[ start ]-name.
    LOOP AT markers INTO DATA(ls_marker) FROM start + 1 WHERE name = lv_name.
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

    CLEAR result.
    CLEAR done.
    DATA(lv_xml) = xml.
    DO.
      DATA(lt_node) = nodes( lv_xml ).
      DATA(lt_marker) = markers( xml    = lv_xml
                                 prefix = prefix
                                 nodes  = lt_node ).

      " the first marker from lv_from on that starts a block
      CLEAR lv_inner.
      DATA(lv_found) = abap_false.
      LOOP AT lt_marker INTO DATA(ls_start) WHERE offset >= lv_from AND kind <> `/`.
        DATA(lv_start_index) = sy-tabix.
        lv_found = abap_true.
        EXIT.
      ENDLOOP.
      IF lv_found = abap_false.
        EXIT.
      ENDIF.
      " whatever is wrong with it, the search goes on behind it
      lv_from = ls_start-offset + strlen( ls_start-text ).

      DATA(ls_end) = end_marker( markers = lt_marker
                                 start   = lv_start_index ).
      IF ls_end IS INITIAL.
        CONTINUE.
      ENDIF.

      " its data
      DATA(lr_data) = lookup( path     = ls_start-name
                              contexts = contexts ).
      IF lr_data IS NOT BOUND.
        CONTINUE.
      ENDIF.
      ASSIGN lr_data->* TO <data>.
      IF ls_start-kind = `#` AND zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <data> ) <> `h`.
        CONTINUE.
      ENDIF.

      " its shape - the parents first: the downport takes no table expression in an ELSEIF
      DATA(lv_siblings) = abap_false.
      IF ls_start-p <> 0 AND ls_end-p <> 0.
        lv_siblings = xsdbool( lt_node[ ls_start-p ]-parent = lt_node[ ls_end-p ]-parent ).
      ENDIF.
      DATA(lv_rows) = abap_false.
      IF ls_start-tr <> 0 AND ls_end-tr <> 0.
        lv_rows = xsdbool( lt_node[ ls_start-tr ]-parent = lt_node[ ls_end-tr ]-parent ).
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
          lv_xml = isolate( xml    = lv_xml
                            prefix = prefix
                            nodes  = lt_node
                            marker = COND #( WHEN ls_end-alone = abap_false THEN ls_end ELSE ls_start ) ).
          lv_from = ls_start-offset.
          CONTINUE.
        ENDIF.
        IF lt_node[ ls_start-run ]-parent <> lt_node[ ls_end-run ]-parent.
          CONTINUE.
        ENDIF.
        DATA(ls_first) = lt_node[ ls_start-run ].
        DATA(ls_first_end) = lt_node[ ls_first-match ].
        DATA(ls_last) = lt_node[ ls_end-run ].
        lv_region = ls_first-offset.
        lv_to = lt_node[ ls_last-match ]-offset + lt_node[ ls_last-match ]-length.
        lv_content = ls_first_end-offset + ls_first_end-length.
        lv_inner = substring( val = lv_xml
                              off = lv_content
                              len = ls_last-offset - lv_content ).

      ELSEIF lv_rows = abap_true AND ( ls_start-tr = ls_end-tr OR lv_siblings = abap_false ).
        " in one table row, or in two of one table: the rows without the markers
        DATA(ls_row) = lt_node[ ls_end-tr ].
        lv_region = lt_node[ ls_start-tr ]-offset.
        lv_content = lv_region.
        lv_to = lt_node[ ls_row-match ]-offset + lt_node[ ls_row-match ]-length.
        lv_inner = cut_markers( xml     = substring( val = lv_xml
                                                     off = lv_region
                                                     len = lv_to - lv_region )
                                offset  = lv_region
                                markers = VALUE #( ( ls_start ) ( ls_end ) ) ).

      ELSEIF lv_siblings = abap_true.
        " in two paragraphs of one parent: what stands between them
        DATA(ls_open_p) = lt_node[ ls_start-p ].
        DATA(ls_open_p_end) = lt_node[ ls_open_p-match ].
        DATA(ls_close_p) = lt_node[ ls_end-p ].
        lv_region = ls_open_p-offset.
        lv_to = lt_node[ ls_close_p-match ]-offset + lt_node[ ls_close_p-match ]-length.
        lv_content = ls_open_p_end-offset + ls_open_p_end-length.
        lv_inner = substring( val = lv_xml
                              off = lv_content
                              len = ls_close_p-offset - lv_content ).
        lt_p = VALUE #( ( ls_start-p ) ( ls_end-p ) ).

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
      DATA(lv_shift) = strlen( lv_expanded ) - ( lv_to - lv_region ).
      CLEAR lt_kept.
      LOOP AT lt_done INTO DATA(ls_done).
        IF ls_done-to <= lv_region.
          INSERT ls_done INTO TABLE lt_kept.
        ELSEIF ls_done-from >= lv_to.
          INSERT VALUE #( from = ls_done-from + lv_shift
                          to   = ls_done-to + lv_shift ) INTO TABLE lt_kept.
        ENDIF.
      ENDLOOP.
      INSERT VALUE #( from = lv_region
                      to   = lv_region + strlen( lv_expanded ) ) INTO TABLE lt_kept.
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

    DATA lt_half TYPE STANDARD TABLE OF ty_s_half WITH EMPTY KEY.
    DATA lt_kept TYPE STANDARD TABLE OF ty_s_half WITH EMPTY KEY.

    CLEAR before.
    CLEAR behind.

    " the bookmarks of the piece, and those of what it became
    DATA(lv_piece) = substring( val = xml
                                off = from
                                len = to - from ).
    IF find( val = lv_piece
             sub = |<{ prefix }bookmark| ) >= 0.
      LOOP AT VALUE string_table( ( lv_piece ) ( kept ) ) INTO DATA(lv_text).
        DATA(lv_kept) = xsdbool( sy-tabix = 2 ).
        LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_text ) INTO DATA(ls_tag)
             WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
               AND ( name = |{ prefix }bookmarkStart| OR name = |{ prefix }bookmarkEnd| ).
          DATA(ls_half) = VALUE ty_s_half( name   = ls_tag-name
                                           offset = ls_tag-offset + from
                                           text   = substring( val = lv_text
                                                               off = ls_tag-offset
                                                               len = ls_tag-length ) ).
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
        IF line_exists( lt_kept[ name = ls_half-name
                                 id   = ls_half-id ] ).
          CONTINUE.
        ENDIF.
        " both halves go: the bookmark stood in what goes - unless it goes from
        " the one marker to the other, around what stays
        DATA(lv_gone) = abap_false.
        LOOP AT lt_half INTO DATA(ls_other) WHERE id = ls_half-id AND name <> ls_half-name.
          IF NOT line_exists( lt_kept[ name = ls_other-name
                                       id   = ls_other-id ] ).
            lv_gone = xsdbool( kept IS INITIAL OR nmin( val1 = ls_half-offset
                                                        val2 = ls_other-offset ) >= content
                                               OR nmax( val1 = ls_half-offset
                                                        val2 = ls_other-offset ) < content ).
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
    LOOP AT ps INTO DATA(lv_p).
      DATA(lv_break) = section_break( xml    = xml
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

    LOOP AT nodes INTO DATA(ls_node) FROM p + 1 TO nodes[ p ]-match
         WHERE name = |{ prefix }sectPr| AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
      DATA(ls_properties) = nodes[ ls_node-parent ].
      IF ls_properties-name <> |{ prefix }pPr| OR ls_properties-parent <> p.
        CONTINUE.
      ENDIF.
      DATA(ls_end) = ls_node.
      IF ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        ls_end = nodes[ ls_node-match ].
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

    ASSIGN table->* TO <table>.
    LOOP AT <table> ASSIGNING FIELD-SYMBOL(<row>).
      DATA(lt_context) = contexts.
      INSERT REF #( <row> ) INTO TABLE lt_context.
      result = result && process( xml      = xml
                                  prefix   = prefix
                                  contexts = lt_context ).
    ENDLOOP.

  ENDMETHOD.

  METHOD markers.

    DATA lv_kind TYPE string.

    DATA(lv_t) = |{ prefix }t|.
    LOOP AT nodes INTO DATA(ls_node) WHERE name = lv_t AND kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
      DATA(lv_t_index) = sy-tabix.
      DATA(lv_start) = ls_node-offset + ls_node-length.
      DATA(lv_text) = substring( val = xml
                                 off = lv_start
                                 len = nodes[ ls_node-match ]-offset - lv_start ).
      IF find( val = lv_text
               sub = `{` ) < 0.
        CONTINUE.
      ENDIF.

      " the run, the paragraph and the row it stands in
      DATA(ls_marker) = VALUE ty_s_marker( t        = lv_t_index
                                           t_offset = ls_node-offset
                                           t_length = ls_node-length ).
      DATA(lv_parent) = ls_node-parent.
      IF lv_parent > 0 AND nodes[ lv_parent ]-name = |{ prefix }r|.
        ls_marker-run = lv_parent.
      ENDIF.
      WHILE lv_parent > 0.
        DATA(lv_name) = nodes[ lv_parent ]-name.
        IF ls_marker-p = 0 AND lv_name = |{ prefix }p|.
          ls_marker-p = lv_parent.
        ELSEIF ls_marker-tr = 0 AND lv_name = |{ prefix }tr|.
          ls_marker-tr = lv_parent.
        ENDIF.
        lv_parent = nodes[ lv_parent ]-parent.
      ENDWHILE.

      DATA(lv_at) = 0.
      DO.
        DATA(lv_open) = find( val = lv_text
                              sub = `{`
                              off = lv_at ).
        IF lv_open < 0.
          EXIT.
        ENDIF.
        DATA(lv_close) = find( val = lv_text
                               sub = `}`
                               off = lv_open ).
        IF lv_close < 0.
          EXIT.
        ENDIF.
        DATA(lv_placeholder) = substring( val = lv_text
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
          DATA(lv_is_text) = abap_false.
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

    DATA(ls_run) = nodes[ marker-run ].
    DATA(ls_run_end) = nodes[ ls_run-match ].
    DATA(ls_t) = nodes[ marker-t ].
    DATA(ls_t_end) = nodes[ ls_t-match ].

    " the run properties go with every piece
    DATA(lv_index) = marker-run + 1.
    WHILE lv_index < ls_run-match.
      DATA(ls_child) = nodes[ lv_index ].
      IF ls_child-name = |{ prefix }rPr|.
        DATA(lv_rpr_end) = COND i( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                                   THEN nodes[ ls_child-match ]-offset + nodes[ ls_child-match ]-length
                                   ELSE ls_child-offset + ls_child-length ).
        lv_rpr = substring( val = xml
                            off = ls_child-offset
                            len = lv_rpr_end - ls_child-offset ).
        EXIT.
      ENDIF.
      lv_index = COND #( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                         THEN ls_child-match + 1
                         ELSE lv_index + 1 ).
    ENDWHILE.

    DATA(lv_open) = substring( val = xml
                               off = ls_run-offset
                               len = ls_run-length ).
    DATA(lv_close) = substring( val = xml
                                off = ls_run_end-offset
                                len = ls_run_end-length ).
    DATA(lv_t_open) = preserve( substring( val = xml
                                           off = ls_t-offset
                                           len = ls_t-length ) ).
    DATA(lv_t_close) = substring( val = xml
                                  off = ls_t_end-offset
                                  len = ls_t_end-length ).
    " what stands in the run before the w:t, and after it
    DATA(lv_pre) = substring( val = xml
                              off = ls_run-offset + ls_run-length
                              len = ls_t-offset - ls_run-offset - ls_run-length ).
    DATA(lv_post) = substring( val = xml
                               off = ls_t_end-offset + ls_t_end-length
                               len = ls_run_end-offset - ls_t_end-offset - ls_t_end-length ).
    DATA(lv_text_from) = ls_t-offset + ls_t-length.
    DATA(lv_before) = substring( val = xml
                                 off = lv_text_from
                                 len = marker-offset - lv_text_from ).
    DATA(lv_marker_end) = marker-offset + strlen( marker-text ).
    DATA(lv_after) = substring( val = xml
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
    DATA(lt_marker) = markers.
    SORT lt_marker BY offset.
    lv_t = -1.
    LOOP AT lt_marker INTO DATA(ls_marker).
      IF ls_marker-t_offset <> lv_t.
        DATA(lv_tag_at) = ls_marker-t_offset - offset.
        result = result && substring( val = xml
                                      off = lv_from
                                      len = lv_tag_at - lv_from )
              && preserve( substring( val = xml
                                      off = lv_tag_at
                                      len = ls_marker-t_length ) ).
        lv_from = lv_tag_at + ls_marker-t_length.
        lv_t = ls_marker-t_offset.
      ENDIF.
      DATA(lv_at) = ls_marker-offset - offset.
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

    DATA lt_change TYPE STANDARD TABLE OF ty_s_change WITH EMPTY KEY.
    DATA lv_result TYPE string.
    DATA lv_last   TYPE string.
    DATA lv_has    TYPE abap_bool.
    DATA lv_from   TYPE i.
    DATA lv_behind TYPE i.
    DATA lv_before TYPE string.
    DATA lv_halves TYPE string.

    result = xml.
    DATA(lv_p) = |{ prefix }p|.
    DATA(lv_tbl) = |{ prefix }tbl|.
    DATA(lv_tr) = |{ prefix }tr|.
    DATA(lv_sdt) = |{ prefix }sdt|.
    DATA(lv_empty_p) = |<{ prefix }p/>|.
    " what may stand behind the last paragraph of a cell without being content:
    " the end of a bookmark, of a comment, of a permission ...
    DATA(lt_content) = VALUE string_table( ( lv_p ) ( lv_tbl ) ( lv_sdt )
                                           ( |{ prefix }customXml| ) ( |{ prefix }altChunk| ) ).
    DATA(lt_holder) = VALUE string_table( ( |{ prefix }hdr| ) ( |{ prefix }ftr| ) ( |{ prefix }footnote| )
                                          ( |{ prefix }endnote| ) ( |{ prefix }txbxContent| ) ).
    " a content control beside the paragraphs, not one of runs, rows or cells
    DATA(lt_block) = lt_holder.
    INSERT |{ prefix }body| INTO TABLE lt_block.
    INSERT |{ prefix }tc| INTO TABLE lt_block.
    " again until nothing changes: the holder of a table that went may be empty then
    DO.
      DATA(lt_node) = nodes( result ).
      CLEAR lt_change.
      lv_behind = 0.
      LOOP AT lt_node INTO DATA(ls_node) WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
        DATA(lv_index) = sy-tabix.
        DATA(ls_end) = lt_node[ ls_node-match ].
        IF ls_node-offset < lv_behind.
          " it goes with the table around it
          CONTINUE.
        ENDIF.
        IF ls_node-name = |{ prefix }sdtContent| AND ls_node-match = lv_index + 1 AND ls_node-parent > 0.
          " a content control that lost its last paragraph
          DATA(lv_around) = lt_node[ ls_node-parent ]-parent.
          IF lv_around > 0.
            DATA(lv_around_name) = lt_node[ lv_around ]-name.
            IF line_exists( lt_block[ table_line = lv_around_name ] ).
              INSERT VALUE #( from = ls_end-offset
                              to   = ls_end-offset
                              text = lv_empty_p ) INTO TABLE lt_change.
            ENDIF.
          ENDIF.
          CONTINUE.
        ENDIF.
        IF ls_node-name <> lv_tbl AND ls_node-name <> |{ prefix }tc|
            AND NOT line_exists( lt_holder[ table_line = ls_node-name ] ).
          CONTINUE.
        ENDIF.
        " the element children: the last one of content, and whether there is one
        CLEAR lv_last.
        lv_has = abap_false.
        DATA(lv_child) = lv_index + 1.
        WHILE lv_child < ls_node-match.
          DATA(ls_child) = lt_node[ lv_child ].
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
            IF line_exists( lt_content[ table_line = ls_child-name ] ).
              lv_last = ls_child-name.
            ENDIF.
            IF ls_child-name = lv_p OR ls_child-name = lv_tbl OR ls_child-name = lv_sdt.
              lv_has = abap_true.
            ENDIF.
          ENDIF.
          lv_child = COND #( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                             THEN ls_child-match + 1
                             ELSE lv_child + 1 ).
        ENDWHILE.

        IF ls_node-name = lv_tbl.
          " its rows, also those in a content control: not those of a table in a cell
          DATA(lv_row) = abap_false.
          LOOP AT lt_node INTO ls_child FROM lv_index + 1 TO ls_node-match
               WHERE name = lv_tr AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
            DATA(lv_parent) = ls_child-parent.
            DATA(lv_above) = lt_node[ lv_parent ]-name.
            WHILE lv_above <> lv_tbl.
              lv_parent = lt_node[ lv_parent ]-parent.
              lv_above = lt_node[ lv_parent ]-name.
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
            INSERT VALUE #( from = ls_node-offset
                            to   = lv_behind
                            text = lv_before && lv_halves ) INTO TABLE lt_change.
          ENDIF.
        ELSEIF ( ls_node-name = |{ prefix }tc| AND lv_last <> lv_p AND lv_last <> lv_sdt )
            OR ( ls_node-name <> |{ prefix }tc| AND lv_has = abap_false ).
          INSERT VALUE #( from = ls_end-offset
                          to   = ls_end-offset
                          text = lv_empty_p ) INTO TABLE lt_change.
        ENDIF.
      ENDLOOP.
      IF lt_change IS INITIAL.
        RETURN.
      ENDIF.
      " a cell is changed at its end, behind the changes in it
      SORT lt_change BY from.
      lv_result = ``.
      lv_from = 0.
      LOOP AT lt_change INTO DATA(ls_change).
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

    DATA(lt_node) = nodes( xml ).
    DATA(lv_drawing) = |{ prefix }drawing|.
    LOOP AT lt_node INTO DATA(ls_node)
         WHERE ( kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open )
           AND ( name = `docPr` OR name CP `*:docPr` ).
      DATA(lv_tag) = substring( val = xml
                                off = ls_node-offset
                                len = ls_node-length ).
      DATA(lv_descr) = condense( zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                      name = `descr` ) ).
      IF is_placeholder( lv_descr ) = abap_false OR lv_descr+1(1) CA `#?!/:`.
        CONTINUE.
      ENDIF.
      " the drawing it describes
      " no table expression in the condition of the WHILE: the downport reads it once
      DATA(lv_parent) = ls_node-parent.
      WHILE lv_parent > 0.
        IF lt_node[ lv_parent ]-name = lv_drawing.
          EXIT.
        ENDIF.
        lv_parent = lt_node[ lv_parent ]-parent.
      ENDWHILE.
      IF lv_parent = 0 OR lt_node[ lv_parent ]-match = 0 OR lt_node[ lv_parent ]-offset < lv_from.
        CONTINUE.
      ENDIF.
      DATA(ls_open) = lt_node[ lv_parent ].
      DATA(ls_close) = lt_node[ ls_open-match ].
      " the run that holds nothing but the drawing goes with it when the picture goes
      DATA(lv_run) = ls_open-parent.
      DATA(lv_only) = abap_false.
      IF lv_run > 0 AND lt_node[ lv_run ]-name = |{ prefix }r| AND lt_node[ lv_run ]-match > 0.
        lv_only = abap_true.
        DATA(lv_child) = lv_run + 1.
        DATA(lv_run_end) = lt_node[ lv_run ]-match.
        WHILE lv_child < lv_run_end.
          DATA(ls_child) = lt_node[ lv_child ].
          IF lv_child <> lv_parent AND ls_child-name <> |{ prefix }rPr|.
            lv_only = abap_false.
          ENDIF.
          lv_child = COND #( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                             THEN ls_child-match + 1
                             ELSE lv_child + 1 ).
        ENDWHILE.
      ENDIF.

      DATA(lr_value) = lookup( path     = substring( val = lv_descr
                                                     off = 1
                                                     len = strlen( lv_descr ) - 2 )
                               contexts = contexts ).
      IF lr_value IS NOT BOUND.
        report( lv_descr ).
        CONTINUE.
      ENDIF.
      ASSIGN lr_value->* TO FIELD-SYMBOL(<image>).
      IF zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <image> ) <> `y`.
        report( lv_descr ).
        CONTINUE.
      ENDIF.

      DATA(lv_new) = ``.
      IF <image> IS NOT INITIAL.
        DATA(lv_shown) = substring( val = xml
                                    off = ls_open-offset
                                    len = ls_close-offset + ls_close-length - ls_open-offset ).
        " a chart or a shape has no picture the image could go into
        IF find( val = lv_shown
                 sub = `:blip` ) >= 0.
          DATA(lv_id) = add_image( <image> ).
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
        ls_open = lt_node[ lv_run ].
        ls_close = lt_node[ ls_open-match ].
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
    DATA(lt_node) = nodes( drawing ).
    LOOP AT lt_node INTO DATA(ls_node)
         WHERE name CP `*:extLst` AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close AND parent > 0.
      IF lt_node[ ls_node-parent ]-name CP `*:blip`.
        INSERT sy-tabix INTO TABLE lt_gone.
      ENDIF.
    ENDLOOP.
    DATA(lv_xml) = without( xml      = drawing
                            nodes    = lt_node
                            elements = lt_gone ).

    LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ) INTO DATA(ls_tag)
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      DATA(lv_tag) = substring( val = lv_xml
                                off = ls_tag-offset
                                len = ls_tag-length ).
      lv_new = lv_tag.
      IF ls_tag-name CP `*:blip`.
        DATA(lv_r) = `r:`.
        LOOP AT VALUE string_table( ( `:embed` ) ( `:link` ) ) INTO DATA(lv_name).
          DATA(lv_found) = find( val = lv_tag
                                 sub = |{ lv_name }=| ).
          IF lv_found < 0.
            CONTINUE.
          ENDIF.
          " the prefix of the relationships, as the picture writes it
          DATA(lv_at) = lv_found.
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

    LOOP AT elements INTO DATA(lv_element).
      DATA(ls_open) = nodes[ lv_element ].
      IF ls_open-offset < lv_from.
        " it goes with the element around it
        CONTINUE.
      ENDIF.
      DATA(ls_end) = ls_open.
      IF ls_open-match > 0.
        ls_end = nodes[ ls_open-match ].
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

    result = tag.
    " any white space may stand before the name
    DATA(lv_tag) = translate( val  = tag
                              from = |\t\r\n|
                              to   = `   ` ).
    LOOP AT VALUE string_table( ( `"` ) ( `'` ) ) INTO DATA(lv_quote).
      DATA(lv_at) = find( val = lv_tag
                          sub = | { name }={ lv_quote }| ).
      IF lv_at < 0.
        CONTINUE.
      ENDIF.
      DATA(lv_end) = find( val = tag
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

    result = xml.
    IF find( val = xml
             sub = `ataBinding` ) < 0 AND find( val = xml
                                                sub = `showingPlcHdr` ) < 0.
      RETURN.
    ENDIF.

    " the content controls around a text or a picture with a placeholder
    DATA(lt_node) = nodes( xml ).
    LOOP AT lt_node INTO DATA(ls_node) WHERE kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
      IF ls_node-name = |{ prefix }t| AND ls_node-match > 0.
        DATA(lv_start) = ls_node-offset + ls_node-length.
        DATA(lv_text) = substring( val = xml
                                   off = lv_start
                                   len = lt_node[ ls_node-match ]-offset - lv_start ).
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
      DATA(lv_parent) = ls_node-parent.
      WHILE lv_parent > 0.
        IF lt_node[ lv_parent ]-name = |{ prefix }sdt| AND NOT line_exists( lt_control[ table_line = lv_parent ] ).
          INSERT lv_parent INTO TABLE lt_control.
        ENDIF.
        lv_parent = lt_node[ lv_parent ]-parent.
      ENDWHILE.
    ENDLOOP.
    LOOP AT lt_node INTO ls_node
         WHERE ( name CP `*:dataBinding` OR name = |{ prefix }showingPlcHdr| )
           AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close AND parent > 0.
      DATA(lv_index) = sy-tabix.
      " its place: w:sdt/w:sdtPr
      DATA(lv_control) = lt_node[ ls_node-parent ]-parent.
      IF line_exists( lt_control[ table_line = lv_control ] ).
        INSERT lv_index INTO TABLE lt_gone.
      ENDIF.
    ENDLOOP.
    result = without( xml      = xml
                      nodes    = lt_node
                      elements = lt_gone ).

  ENDMETHOD.

  METHOD has_placeholder.

    DATA(lv_at) = 0.
    DO.
      DATA(lv_open) = find( val = text
                            sub = `{`
                            off = lv_at ).
      IF lv_open < 0.
        RETURN.
      ENDIF.
      DATA(lv_close) = find( val = text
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

    DATA(lv_type) = image_type( content ).
    IF lv_type IS INITIAL OR mo_pkg IS NOT BOUND.
      RETURN.
    ENDIF.
    DATA(lv_extension) = COND string( WHEN lv_type = `image/png` THEN `png` ELSE `jpeg` ).
    " beside the part, under media/, a name the package does not have yet
    DATA(lv_slash) = find( val = mv_part
                           sub = `/`
                           occ = -1 ).
    DATA(lv_folder) = COND string( WHEN lv_slash >= 0 THEN substring( val = mv_part
                                                                      len = lv_slash + 1 ) ).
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
    DATA(lv_xml) = images( xml      = xml
                           prefix   = prefix
                           contexts = contexts ).
    DATA(lv_t) = |{ prefix }t|.
    DATA(lv_close) = |</{ lv_t }>|.
    LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ) INTO DATA(ls_tag)
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND name = lv_t.
      IF ls_tag-offset < lv_from.
        CONTINUE.
      ENDIF.
      " a w:t holds text only: its end is the next close tag
      DATA(lv_start) = ls_tag-offset + ls_tag-length.
      DATA(lv_end) = find( val = lv_xml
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

    CLEAR result.
    changed = abap_false.
    DATA(lv_at) = 0.
    DO.
      DATA(lv_open) = find( val = text
                            sub = `{`
                            off = lv_at ).
      IF lv_open < 0.
        EXIT.
      ENDIF.
      DATA(lv_close) = find( val = text
                             sub = `}`
                             off = lv_open ).
      IF lv_close < 0.
        EXIT.
      ENDIF.
      DATA(lv_placeholder) = substring( val = text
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

    CLEAR text.
    found = abap_false.
    SPLIT name AT `:` INTO lv_path lv_format lv_option.

    DATA(lr_value) = lookup( path     = lv_path
                             contexts = contexts ).
    IF lr_value IS NOT BOUND.
      RETURN.
    ENDIF.

    ASSIGN lr_value->* TO <node>.
    " a structure, a table or a reference is no text
    DATA(lv_kind) = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <node> ).
    IF lv_kind = `u` OR lv_kind = `v` OR lv_kind = `h` OR lv_kind = `l` OR lv_kind = `r`.
      RETURN.
    ENDIF.

    lv_option = condense( lv_option ).
    DATA(lv_shown) = condense( |{ <node> }| ).
    CASE to_lower( condense( lv_format ) ).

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
        DATA(lv_currency) = option_value( option   = lv_option
                                          contexts = contexts ).
        text = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = <node>
                                                                     currency = lv_currency ).
        IF lv_currency IS NOT INITIAL AND text IS NOT INITIAL.
          text = |{ text } { lv_currency }|.
        ENDIF.

      WHEN `quantity`.
        DATA(lv_unit) = option_value( option   = lv_option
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

    DATA(lv_text) = condense( |{ val }| ).
    result = xsdbool( strlen( lv_text ) = len AND lv_text CO `0123456789` ).

  ENDMETHOD.

  METHOD component.

    FIELD-SYMBOLS <node> TYPE any.

    DATA(lv_path) = to_upper( condense( path ) ).
    IF lv_path IS INITIAL.
      RETURN.
    ENDIF.
    SPLIT lv_path AT `-` INTO TABLE DATA(lt_part).

    ASSIGN data TO <node>.
    LOOP AT lt_part INTO DATA(lv_part).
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

    IF name IS INITIAL.
      RETURN.
    ENDIF.
    DATA(lv_kind) = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( node ).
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
        LOOP AT zabapdoc_cl_adoc_docx_context=>rtti_get_t_attri_by_oref( lo_object ) ASSIGNING FIELD-SYMBOL(<attribute>)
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
      result = REF #( <component> ).
    ENDIF.

  ENDMETHOD.

  METHOD as_text.

    DATA(lv_text) = replace( val  = val
                             sub  = |\r\n|
                             with = |\n|
                             occ  = 0 ).
    lv_text = replace( val  = lv_text
                       sub  = |\r|
                       with = |\n|
                       occ  = 0 ).
    SPLIT lv_text AT |\n| INTO TABLE DATA(lt_line).
    LOOP AT lt_line INTO DATA(lv_line).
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

    DATA(lv_prefix) = prefix( xml ).

    " paragraph by paragraph first: runs join with their siblings, and those
    " stand in one paragraph - a part of many placeholders is then not read
    " anew for each of them. The paragraph of a text box goes with the one
    " around it
    DATA(lv_p) = |{ lv_prefix }p|.
    LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_tags( xml ) INTO DATA(ls_tag) WHERE name = lv_p.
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
        DATA(lv_end) = ls_tag-offset + ls_tag-length.
        DATA(lv_piece) = substring( val = xml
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

    result = xml.
    DATA(lt_node) = nodes( xml ).
    DATA(lv_r) = |{ prefix }r|.
    DATA(lv_proof) = |{ prefix }proofErr|.

    LOOP AT lt_node INTO DATA(ls_parent) WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      DATA(lv_parent) = sy-tabix.
      " the children of the element: chains of runs of text with nothing
      " but proofing marks and marks of places between them
      CLEAR lt_chain.
      DATA(lv_index) = lv_parent + 1.
      DATA(lv_end) = COND i( WHEN ls_parent-match > 0 THEN ls_parent-match ELSE lines( lt_node ) + 1 ).
      WHILE lv_index <= lv_end.
        DATA(ls_child) = VALUE ty_s_node( ).
        IF lv_index < lv_end.
          ls_child = lt_node[ lv_index ].
        ENDIF.
        DATA(lv_breaks) = abap_true.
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
          DATA(lv_from) = 0.
          DO.
            DATA(lv_open) = find( val = lv_all
                                  sub = `{`
                                  off = lv_from ).
            IF lv_open < 0.
              EXIT.
            ENDIF.
            DATA(lv_close) = find( val = lv_all
                                   sub = `}`
                                   off = lv_open ).
            IF lv_close < 0.
              EXIT.
            ENDIF.
            DATA(lv_candidate) = substring( val = lv_all
                                            off = lv_open
                                            len = lv_close - lv_open + 1 ).
            IF is_placeholder( lv_candidate ) = abap_false.
              lv_from = lv_open + 1.
              CONTINUE.
            ENDIF.
            " the runs of its first and its last character
            DATA(lv_first) = 0.
            DATA(lv_last) = 0.
            DATA(lv_at) = 0.
            LOOP AT lt_chain INTO ls_run.
              DATA(lv_run_end) = lv_at + strlen( ls_run-text ).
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
            DATA(ls_first) = lt_chain[ lv_first ].
            DATA(ls_last) = lt_chain[ lv_last ].
            DATA(lv_start_of_last) = 0.
            LOOP AT lt_chain INTO ls_run TO lv_last - 1.
              lv_start_of_last = lv_start_of_last + strlen( ls_run-text ).
            ENDLOOP.
            DATA(lv_start_of_first) = 0.
            LOOP AT lt_chain INTO ls_run TO lv_first - 1.
              lv_start_of_first = lv_start_of_first + strlen( ls_run-text ).
            ENDLOOP.
            DATA(lv_new_first) = substring( val = lv_all
                                            off = lv_start_of_first
                                            len = lv_close + 1 - lv_start_of_first ).
            DATA(lv_rest_of_last) = substring( val = lv_all
                                               off = lv_close + 1
                                               len = lv_start_of_last + strlen( ls_last-text ) - lv_close - 1 ).

            DATA(ls_t_open) = lt_node[ ls_first-t_open ].
            DATA(ls_t_close) = lt_node[ ls_first-t_close ].
            DATA(ls_last_run) = lt_node[ ls_last-run ].
            DATA(ls_last_end) = lt_node[ ls_last_run-match ].
            " what stands behind the first run up to the end of the last one
            DATA(lv_tail) = marks( xml    = xml
                                   prefix = prefix
                                   nodes  = lt_node
                                   first  = ls_first-run
                                   last   = ls_last-run ).
            IF lv_rest_of_last IS NOT INITIAL.
              DATA(ls_last_t_open) = lt_node[ ls_last-t_open ].
              DATA(ls_last_t_close) = lt_node[ ls_last-t_close ].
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
            DATA(ls_first_end) = lt_node[ lt_node[ ls_first-run ]-match ].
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

    result = xsdbool( node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
                      AND ( node-name = |{ prefix }bookmarkStart| OR node-name = |{ prefix }bookmarkEnd|
                         OR node-name = |{ prefix }commentRangeStart| OR node-name = |{ prefix }commentRangeEnd| ) ).

  ENDMETHOD.

  METHOD marks.

    LOOP AT nodes INTO DATA(ls_node) FROM first TO last.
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

    CLEAR result.
    is_text = abap_false.
    DATA(ls_run) = nodes[ run ].
    IF ls_run-match = 0.
      RETURN.
    ENDIF.
    result-run = run.
    DATA(lv_index) = run + 1.
    WHILE lv_index < ls_run-match.
      DATA(ls_child) = nodes[ lv_index ].
      IF ls_child-name = |{ prefix }t| AND ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_count = lv_count + 1.
        result-t_open = lv_index.
        result-t_close = ls_child-match.
        IF result-t_close = 0.
          RETURN.
        ENDIF.
        result-text = substring( val = xml
                                 off = ls_child-offset + ls_child-length
                                 len = nodes[ result-t_close ]-offset - ls_child-offset - ls_child-length ).
      ELSEIF ls_child-name <> |{ prefix }rPr| AND ls_child-name <> |{ prefix }lastRenderedPageBreak|.
        " a tab, a break, a drawing, a field: no run of text
        RETURN.
      ENDIF.
      lv_index = COND #( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                         THEN ls_child-match + 1
                         ELSE lv_index + 1 ).
    ENDWHILE.
    is_text = xsdbool( lv_count = 1 ).

  ENDMETHOD.

  METHOD preserve.

    IF zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = tag
                                            name = `xml:space` ) = `preserve`.
      result = tag.
      RETURN.
    ENDIF.
    " behind the name of the tag
    DATA(lv_at) = find_any_of( val = tag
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

    result = abap_false.
    DATA(lv_length) = strlen( val ).
    IF lv_length < 3 OR val(1) <> `{` OR substring( val = val
                                                    off = lv_length - 1 ) <> `}`.
      RETURN.
    ENDIF.
    DATA(lv_inner) = substring( val = val
                                off = 1
                                len = lv_length - 2 ).
    IF lv_inner(1) CA `#?!/`.
      lv_inner = substring( val = lv_inner
                            off = 1 ).
    ENDIF.
    IF lv_inner IS INITIAL.
      RETURN.
    ENDIF.
    DATA(lv_colon) = find( val = lv_inner
                           sub = `:` ).
    DATA(lv_name) = COND string( WHEN lv_colon < 0 THEN lv_inner
                                 ELSE substring( val = lv_inner
                                                 len = lv_colon ) ).
    DATA(lv_format) = COND string( WHEN lv_colon >= 0 THEN substring( val = lv_inner
                                                                      off = lv_colon ) ).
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
