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
"! row: the row is repeated and the markers go. Otherwise the paragraphs
"! and tables between the two paragraphs that hold the markers are
"! repeated, and those two paragraphs go. An empty table leaves nothing; a
"! table that loses its last row goes as a whole, and a cell that loses
"! its last paragraph gets an empty one.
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

    "! A text as the text of a w:t: escaped, a line break as a w:br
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
    DATA temp47 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF temp47.
    DATA temp48 TYPE string_table.
    DATA lt_part LIKE temp48.
    DATA temp50 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
      DATA temp51 LIKE sy-subrc.
    DATA temp52 TYPE REF TO data.
DATA temp55 TYPE ty_t_context.
DATA lt_context LIKE temp55.
    DATA temp53 TYPE ty_t_part_xml.
    DATA lt_filled LIKE temp53.
    DATA lv_part LIKE LINE OF lt_part.
      DATA temp54 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_part_xml.
    DATA ls_filled LIKE LINE OF lt_filled.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( template ).
    temp47 = lo_pkg->rels( ).
    LOOP AT temp47 INTO ls_rel WHERE type = cs_rel-office_document AND external = abap_false.
      lv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF lv_main IS INITIAL OR lo_pkg->has( lv_main ) = abap_false.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_TEMPLATE - the package has no main document`.
    ENDIF.

    " the main document and the parts of its text: headers, footers, notes
    CLEAR temp48.
    INSERT lv_main INTO TABLE temp48.
    lt_part = temp48.
    temp50 = lo_pkg->rels( lv_main ).
    LOOP AT temp50 INTO ls_rel
         WHERE external = abap_false
           AND ( type = cs_rel-header OR type = cs_rel-footer OR type = cs_rel-footnotes OR type = cs_rel-endnotes ).
      READ TABLE lt_part WITH KEY table_line = ls_rel-part TRANSPORTING NO FIELDS.
      temp51 = sy-subrc.
      IF lo_pkg->has( ls_rel-part ) = abap_true AND NOT temp51 = 0.
        INSERT ls_rel-part INTO TABLE lt_part.
      ENDIF.
    ENDLOOP.

    CREATE OBJECT result.
    result->mo_pkg = lo_pkg.
GET REFERENCE OF data INTO temp52.
CLEAR temp55.
INSERT temp52 INTO TABLE temp55.
lt_context = temp55.
    CLEAR temp53.
    lt_filled = temp53.
    LOOP AT lt_part INTO lv_part.
      result->mv_part = lv_part.
      CLEAR temp54.
      temp54-name = lv_part.
      temp54-xml = result->part( xml = lo_pkg->get_text( lv_part ) contexts = lt_context ).
      INSERT temp54 INTO TABLE lt_filled.
    ENDLOOP.
    renumber( CHANGING parts = lt_filled ).
    LOOP AT lt_filled INTO ls_filled.
      IF ls_filled-xml <> lo_pkg->get_text( ls_filled-name ).
        lo_pkg->set_text( name = ls_filled-name
                          text = ls_filled-xml ).
      ENDIF.
    ENDLOOP.
    result->mv_document = lo_pkg->render( ).

  ENDMETHOD.

  METHOD document.

    result = mv_document.

  ENDMETHOD.

  METHOD missing.

    result = mt_missing.

  ENDMETHOD.

  METHOD report.

    DATA temp55 LIKE sy-subrc.
    READ TABLE mt_missing WITH KEY table_line = placeholder TRANSPORTING NO FIELDS.
    temp55 = sy-subrc.
    IF NOT temp55 = 0.
      INSERT placeholder INTO TABLE mt_missing.
    ENDIF.

  ENDMETHOD.

  METHOD part.

    DATA lv_prefix TYPE string.
    lv_prefix = prefix( xml ).
    result = process( xml      = join( xml )
                      prefix   = lv_prefix
                      contexts = contexts ).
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
      DATA temp56 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
      DATA ls_tag LIKE LINE OF temp56.
        DATA lv_tag TYPE string.
    FIELD-SYMBOLS <part> LIKE LINE OF parts.
      DATA lv_result TYPE string.
      DATA temp57 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
        DATA lv_new LIKE lv_tag.
          DATA temp58 LIKE sy-subrc.
          DATA temp59 LIKE sy-tabix.
          DATA temp60 LIKE sy-subrc.
          DATA temp61 LIKE sy-tabix.
            DATA temp62 TYPE ty_s_pending.
          DATA lv_name TYPE string.
          DATA temp63 TYPE string.
          DATA temp65 LIKE sy-subrc.
          DATA temp66 LIKE sy-subrc.
          DATA temp67 LIKE sy-tabix.
              DATA lv_suffix TYPE string.
              DATA lv_base LIKE lv_name.
              DATA temp64 TYPE string.
              DATA temp68 LIKE sy-subrc.
              DATA temp69 LIKE sy-subrc.
              DATA temp70 LIKE sy-tabix.
          DATA temp2 TYPE string.
          DATA ls_pending LIKE LINE OF lt_pending.
            DATA lv_pending LIKE sy-tabix.
    LOOP AT parts INTO ls_part.
      lv_prefix = prefix( ls_part-xml ).
      temp56 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( ls_part-xml ).
      LOOP AT temp56 INTO ls_tag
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
      temp57 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( <part>-xml ).
      LOOP AT temp57 INTO ls_tag
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_tag = substring( val = <part>-xml
                            off = ls_tag-offset
                            len = ls_tag-length ).
        lv_new = lv_tag.
        IF ls_tag-name = `docPr` OR ls_tag-name CP `*:docPr`.
          lv_value = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                          name = `id` ).
          temp59 = sy-tabix.
          READ TABLE lt_drawing WITH KEY table_line = lv_value TRANSPORTING NO FIELDS.
          temp58 = sy-subrc.
          sy-tabix = temp59.
          IF temp58 = 0.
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
          temp61 = sy-tabix.
          READ TABLE lt_id WITH KEY table_line = lv_value TRANSPORTING NO FIELDS.
          temp60 = sy-subrc.
          sy-tabix = temp61.
          IF temp60 = 0.
            lv_max_id = lv_max_id + 1.
            " its end follows with the old id
            CLEAR temp62.
            temp62-old = lv_value.
            temp62-new = |{ lv_max_id }|.
            INSERT temp62 INTO TABLE lt_pending.
            lv_value = |{ lv_max_id }|.
            lv_new = set_attr( tag   = lv_new
                               name  = |{ lv_prefix }id|
                               value = lv_value ).
          ENDIF.
          INSERT lv_value INTO TABLE lt_id.
          lv_name = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                               name = |{ lv_prefix }name| ).
          temp63 = to_lower( lv_name ).
          IF lv_name IS NOT INITIAL.
            temp66 = sy-subrc.
            temp67 = sy-tabix.
            READ TABLE lt_name WITH KEY table_line = temp63 TRANSPORTING NO FIELDS.
            temp65 = sy-subrc.
            sy-subrc = temp66.
            sy-tabix = temp67.
          ENDIF.
          IF lv_name IS NOT INITIAL AND temp65 = 0.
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
              temp64 = to_lower( lv_base && lv_suffix ).
              temp69 = sy-subrc.
              temp70 = sy-tabix.
              READ TABLE lt_name WITH KEY table_line = temp64 TRANSPORTING NO FIELDS.
              temp68 = sy-subrc.
              sy-subrc = temp69.
              sy-tabix = temp70.
              IF NOT temp68 = 0.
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

    DATA temp65 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp65.
      DATA temp66 TYPE ty_s_mark.
      DATA temp1 TYPE xsdboolean.
      DATA ls_mark LIKE temp66.
      DATA temp67 LIKE sy-subrc.
        DATA temp68 TYPE ty_s_use.
        DATA temp4 TYPE xsdboolean.
        DATA temp5 TYPE xsdboolean.
    temp65 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( xml ).
    LOOP AT temp65 INTO ls_tag
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty
           AND ( name = |{ prefix }bookmarkStart| OR name = |{ prefix }bookmarkEnd| ).
      CLEAR temp66.
      temp66-id = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag = substring( val = xml off = ls_tag-offset len = ls_tag-length ) name = |{ prefix }id| ).
      temp1 = boolc( ls_tag-name = |{ prefix }bookmarkStart| ).
      temp66-start = temp1.
      temp66-offset = ls_tag-offset.
      temp66-length = ls_tag-length.
      ls_mark = temp66.
      INSERT ls_mark INTO TABLE lt_mark.
      READ TABLE lt_use WITH KEY id = ls_mark-id TRANSPORTING NO FIELDS.
      temp67 = sy-subrc.
      IF NOT temp67 = 0.
        CLEAR temp68.
        temp68-id = ls_mark-id.
        INSERT temp68 INTO TABLE lt_use.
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
        temp4 = boolc( <use>-open > 0 AND <use>-ends <= <use>-open ).
        lv_drop = temp4.
        IF lv_drop = abap_false.
          <use>-open = <use>-open + 1.
        ENDIF.
      ELSE.
        " its bookmark is closed already
        temp5 = boolc( <use>-open = 0 AND <use>-closed = abap_true ).
        lv_drop = temp5.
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
    DATA temp71 TYPE string_table.
    DATA temp69 LIKE temp71.
    DATA lv_quote LIKE LINE OF temp69.
      DATA lv_at TYPE i.
      DATA lv_start TYPE i.
      DATA lv_end TYPE i.

    result = tag.
    " any white space may stand before the name: a line feed in indented XML
    lv_tag = translate( val  = tag
                              from = |\t\r\n|
                              to   = `   ` ).
    CLEAR temp71.
    INSERT `"` INTO TABLE temp71.
    INSERT `'` INTO TABLE temp71.
    temp69 = temp71.
    LOOP AT temp69 INTO lv_quote.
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
      FIELD-SYMBOLS <temp73> LIKE LINE OF contexts.
      DATA temp74 LIKE sy-tabix.
    lv_index = lines( contexts ).
    WHILE lv_index > 0.
      " in two steps: the downport makes READ TABLE ... ASSIGNING of
      " ASSIGN table[ i ]->*, which assigns the reference, not the data
      temp74 = sy-tabix.
      READ TABLE contexts INDEX lv_index ASSIGNING <temp73>.
      sy-tabix = temp74.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      lr_context = <temp73>.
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
    DATA temp70 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_range.
    DATA ls_range LIKE LINE OF temp70.
      DATA lv_shift TYPE i.
      DATA ls_done LIKE LINE OF lt_expanded.
        DATA temp71 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.
    temp70 = block_ranges( xml = xml prefix = prefix ).
    LOOP AT temp70 INTO ls_range.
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
        CLEAR temp71.
        temp71-from = ls_done-from + lv_shift.
        temp71-to = ls_done-to + lv_shift.
        INSERT temp71 INTO TABLE lt_done.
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
      FIELD-SYMBOLS <temp72> LIKE LINE OF lt_node.
      DATA temp73 LIKE sy-tabix.
      FIELD-SYMBOLS <temp75> LIKE LINE OF lt_node.
      DATA temp76 LIKE sy-tabix.
      FIELD-SYMBOLS <temp13> LIKE LINE OF lt_node.
      DATA temp14 LIKE sy-tabix.
      FIELD-SYMBOLS <temp1> LIKE LINE OF lt_node.
      DATA temp2 LIKE sy-tabix.
      DATA ls_close LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp77> LIKE LINE OF lt_node.
      DATA temp78 LIKE sy-tabix.
      FIELD-SYMBOLS <temp15> LIKE LINE OF lt_node.
      DATA temp16 LIKE sy-tabix.
      DATA temp74 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.
      FIELD-SYMBOLS <temp79> LIKE LINE OF lt_node.
      DATA temp80 LIKE sy-tabix.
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
      " markers with different parents enclose no block
      temp73 = sy-tabix.
      READ TABLE lt_node INDEX lv_first ASSIGNING <temp72>.
      sy-tabix = temp73.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      temp76 = sy-tabix.
      READ TABLE lt_node INDEX lv_last ASSIGNING <temp75>.
      sy-tabix = temp76.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      IF NOT ( <temp72>-parent <> <temp75>-parent ).
        temp14 = sy-tabix.
        READ TABLE lt_node INDEX lv_first ASSIGNING <temp13>.
        sy-tabix = temp14.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF NOT ( <temp72>-parent <> <temp75>-parent ) AND NOT ( <temp13>-match = 0 ).
        temp2 = sy-tabix.
        READ TABLE lt_node INDEX lv_last ASSIGNING <temp1>.
        sy-tabix = temp2.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF <temp72>-parent <> <temp75>-parent
          OR <temp13>-match = 0 OR <temp1>-match = 0.
        CONTINUE.
      ENDIF.
      temp78 = sy-tabix.
      temp16 = sy-tabix.
      READ TABLE lt_node INDEX lv_last ASSIGNING <temp15>.
      sy-tabix = temp16.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      READ TABLE lt_node INDEX <temp15>-match ASSIGNING <temp77>.
      sy-tabix = temp78.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_close = <temp77>.
      CLEAR temp74.
      temp80 = sy-tabix.
      READ TABLE lt_node INDEX lv_first ASSIGNING <temp79>.
      sy-tabix = temp80.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      temp74-from = <temp79>-offset.
      temp74-to = ls_close-offset + ls_close-length.
      INSERT temp74 INTO TABLE lt_range.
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
    FIELD-SYMBOLS <temp81> LIKE LINE OF markers.
    DATA temp82 LIKE sy-tabix.
    DATA ls_marker LIKE LINE OF markers.
    temp82 = sy-tabix.
    READ TABLE markers INDEX start ASSIGNING <temp81>.
    sy-tabix = temp82.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    lv_name = <temp81>-name.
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
        FIELD-SYMBOLS <temp75> LIKE LINE OF lt_node.
        DATA temp76 LIKE sy-tabix.
        FIELD-SYMBOLS <temp83> LIKE LINE OF lt_node.
        DATA temp85 LIKE sy-tabix.
        DATA temp6 TYPE xsdboolean.
          DATA temp77 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker.
        FIELD-SYMBOLS <temp78> LIKE LINE OF lt_node.
        DATA temp79 LIKE sy-tabix.
        FIELD-SYMBOLS <temp87> LIKE LINE OF lt_node.
        DATA temp90 LIKE sy-tabix.
        DATA ls_first LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp91> LIKE LINE OF lt_node.
        DATA temp92 LIKE sy-tabix.
        DATA ls_first_end LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp93> LIKE LINE OF lt_node.
        DATA temp94 LIKE sy-tabix.
        DATA ls_last LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp95> LIKE LINE OF lt_node.
        DATA temp96 LIKE sy-tabix.
        FIELD-SYMBOLS <temp80> LIKE LINE OF lt_node.
        DATA temp81 LIKE sy-tabix.
        FIELD-SYMBOLS <temp97> LIKE LINE OF lt_node.
        DATA temp98 LIKE sy-tabix.
        DATA ls_row LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp99> LIKE LINE OF lt_node.
        DATA temp100 LIKE sy-tabix.
        FIELD-SYMBOLS <temp82> LIKE LINE OF lt_node.
        DATA temp83 LIKE sy-tabix.
        FIELD-SYMBOLS <temp101> LIKE LINE OF lt_node.
        DATA temp102 LIKE sy-tabix.
        DATA temp84 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_marker.
        DATA ls_open_p LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp103> LIKE LINE OF lt_node.
        DATA temp104 LIKE sy-tabix.
        DATA ls_open_p_end LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp105> LIKE LINE OF lt_node.
        DATA temp106 LIKE sy-tabix.
        DATA ls_close_p LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp107> LIKE LINE OF lt_node.
        DATA temp108 LIKE sy-tabix.
        FIELD-SYMBOLS <temp86> LIKE LINE OF lt_node.
        DATA temp87 LIKE sy-tabix.
        FIELD-SYMBOLS <temp109> LIKE LINE OF lt_node.
        DATA temp110 LIKE sy-tabix.
      DATA lv_shift TYPE i.
      DATA ls_done LIKE LINE OF lt_done.
          DATA temp88 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.
      DATA temp89 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_range.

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
        temp76 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-p ASSIGNING <temp75>.
        sy-tabix = temp76.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp85 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-p ASSIGNING <temp83>.
        sy-tabix = temp85.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp6 = boolc( <temp75>-parent = <temp83>-parent ).
        lv_siblings = temp6.
      ENDIF.
      " the content of a block that stood in one paragraph is runs without a
      " paragraph around them: two markers there stand in one paragraph as well
      IF ls_start-p = ls_end-p AND ( ls_start-p <> 0 OR ( ls_start-run <> 0 AND ls_end-run <> 0 ) ).
        " in one paragraph: each marker in a run of its own, then the runs between
        IF ls_start-run = 0 OR ls_end-run = 0.
          CONTINUE.
        ENDIF.
        IF ls_start-alone = abap_false OR ls_end-alone = abap_false.
          IF ls_end-alone = abap_false.
            temp77 = ls_end.
          ELSE.
            temp77 = ls_start.
          ENDIF.
          lv_xml = isolate( xml    = lv_xml
                            prefix = prefix
                            nodes  = lt_node
                            marker = temp77 ).
          lv_from = ls_start-offset.
          CONTINUE.
        ENDIF.
        temp79 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-run ASSIGNING <temp78>.
        sy-tabix = temp79.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp90 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-run ASSIGNING <temp87>.
        sy-tabix = temp90.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        IF <temp78>-parent <> <temp87>-parent.
          CONTINUE.
        ENDIF.
        temp92 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-run ASSIGNING <temp91>.
        sy-tabix = temp92.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_first = <temp91>.
        temp94 = sy-tabix.
        READ TABLE lt_node INDEX ls_first-match ASSIGNING <temp93>.
        sy-tabix = temp94.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_first_end = <temp93>.
        temp96 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-run ASSIGNING <temp95>.
        sy-tabix = temp96.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_last = <temp95>.
        lv_region = ls_first-offset.
        temp81 = sy-tabix.
        READ TABLE lt_node INDEX ls_last-match ASSIGNING <temp80>.
        sy-tabix = temp81.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp98 = sy-tabix.
        READ TABLE lt_node INDEX ls_last-match ASSIGNING <temp97>.
        sy-tabix = temp98.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_to = <temp80>-offset + <temp97>-length.
        lv_inner = substring( val = lv_xml
                              off = ls_first_end-offset + ls_first_end-length
                              len = ls_last-offset - ls_first_end-offset - ls_first_end-length ).

      ELSEIF ls_start-tr <> 0 AND ls_start-tr = ls_end-tr.
        " in one table row: the row without the markers
        temp100 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-tr ASSIGNING <temp99>.
        sy-tabix = temp100.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_row = <temp99>.
        lv_region = ls_row-offset.
        temp83 = sy-tabix.
        READ TABLE lt_node INDEX ls_row-match ASSIGNING <temp82>.
        sy-tabix = temp83.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp102 = sy-tabix.
        READ TABLE lt_node INDEX ls_row-match ASSIGNING <temp101>.
        sy-tabix = temp102.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_to = <temp82>-offset + <temp101>-length.
        CLEAR temp84.
        INSERT ls_start INTO TABLE temp84.
        INSERT ls_end INTO TABLE temp84.
        lv_inner = cut_markers( xml     = substring( val = lv_xml
                                                     off = lv_region
                                                     len = lv_to - lv_region )
                                offset  = lv_region
                                markers = temp84 ).

      ELSEIF lv_siblings = abap_true.
        " in two paragraphs of one parent: what stands between them
        temp104 = sy-tabix.
        READ TABLE lt_node INDEX ls_start-p ASSIGNING <temp103>.
        sy-tabix = temp104.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_open_p = <temp103>.
        temp106 = sy-tabix.
        READ TABLE lt_node INDEX ls_open_p-match ASSIGNING <temp105>.
        sy-tabix = temp106.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_open_p_end = <temp105>.
        temp108 = sy-tabix.
        READ TABLE lt_node INDEX ls_end-p ASSIGNING <temp107>.
        sy-tabix = temp108.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_close_p = <temp107>.
        lv_region = ls_open_p-offset.
        temp87 = sy-tabix.
        READ TABLE lt_node INDEX ls_close_p-match ASSIGNING <temp86>.
        sy-tabix = temp87.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        temp110 = sy-tabix.
        READ TABLE lt_node INDEX ls_close_p-match ASSIGNING <temp109>.
        sy-tabix = temp110.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_to = <temp86>-offset + <temp109>-length.
        lv_inner = substring( val = lv_xml
                              off = ls_open_p_end-offset + ls_open_p_end-length
                              len = ls_close_p-offset - ls_open_p_end-offset - ls_open_p_end-length ).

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
          CLEAR temp88.
          temp88-from = ls_done-from + lv_shift.
          temp88-to = ls_done-to + lv_shift.
          INSERT temp88 INTO TABLE lt_kept.
        ENDIF.
      ENDLOOP.
      CLEAR temp89.
      temp89-from = lv_region.
      temp89-to = lv_region + strlen( lv_expanded ).
      INSERT temp89 INTO TABLE lt_kept.
      SORT lt_kept BY from.
      lt_done = lt_kept.
      lv_from = lv_region + strlen( lv_expanded ).
    ENDDO.

    result = lv_xml.
    done = lt_done.

  ENDMETHOD.

  METHOD repeat_rows.

    FIELD-SYMBOLS <table> TYPE ANY TABLE.
    FIELD-SYMBOLS <row> TYPE ANY.
      DATA lt_context LIKE contexts.
      DATA temp90 TYPE REF TO data.

    ASSIGN table->* TO <table>.
    LOOP AT <table> ASSIGNING <row>.
      lt_context = contexts.
GET REFERENCE OF <row> INTO temp90.
INSERT temp90 INTO TABLE lt_context.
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
      FIELD-SYMBOLS <temp111> LIKE LINE OF nodes.
      DATA temp112 LIKE sy-tabix.
      DATA temp91 TYPE ty_s_marker.
      DATA ls_marker LIKE temp91.
      DATA lv_parent LIKE ls_node-parent.
      FIELD-SYMBOLS <temp92> LIKE LINE OF nodes.
      DATA temp93 LIKE sy-tabix.
        DATA lv_name TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-name.
        FIELD-SYMBOLS <temp113> LIKE LINE OF nodes.
        DATA temp114 LIKE sy-tabix.
        FIELD-SYMBOLS <temp94> LIKE LINE OF nodes.
        DATA temp95 LIKE sy-tabix.
      DATA lv_at TYPE i.
        DATA lv_open TYPE i.
        DATA lv_close TYPE i.
        DATA lv_placeholder TYPE string.
          DATA lv_is_text LIKE abap_false.
    lv_t = |{ prefix }t|.
    LOOP AT nodes INTO ls_node WHERE name = lv_t AND kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
      lv_t_index = sy-tabix.
      lv_start = ls_node-offset + ls_node-length.
      temp112 = sy-tabix.
      READ TABLE nodes INDEX ls_node-match ASSIGNING <temp111>.
      sy-tabix = temp112.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      lv_text = substring( val = xml
                                 off = lv_start
                                 len = <temp111>-offset - lv_start ).
      IF find( val = lv_text
               sub = `{` ) < 0.
        CONTINUE.
      ENDIF.

      " the run, the paragraph and the row it stands in
      CLEAR temp91.
      temp91-t = lv_t_index.
      temp91-t_offset = ls_node-offset.
      temp91-t_length = ls_node-length.
      ls_marker = temp91.
      lv_parent = ls_node-parent.
      IF lv_parent > 0.
        temp93 = sy-tabix.
        READ TABLE nodes INDEX lv_parent ASSIGNING <temp92>.
        sy-tabix = temp93.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_parent > 0 AND <temp92>-name = |{ prefix }r|.
        ls_marker-run = lv_parent.
      ENDIF.
      WHILE lv_parent > 0.
        temp114 = sy-tabix.
        READ TABLE nodes INDEX lv_parent ASSIGNING <temp113>.
        sy-tabix = temp114.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_name = <temp113>-name.
        IF ls_marker-p = 0 AND lv_name = |{ prefix }p|.
          ls_marker-p = lv_parent.
        ELSEIF ls_marker-tr = 0 AND lv_name = |{ prefix }tr|.
          ls_marker-tr = lv_parent.
        ENDIF.
        temp95 = sy-tabix.
        READ TABLE nodes INDEX lv_parent ASSIGNING <temp94>.
        sy-tabix = temp95.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_parent = <temp94>-parent.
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
    FIELD-SYMBOLS <temp115> LIKE LINE OF nodes.
    DATA temp116 LIKE sy-tabix.
    DATA ls_run_end LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp117> LIKE LINE OF nodes.
    DATA temp118 LIKE sy-tabix.
    DATA ls_t LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp119> LIKE LINE OF nodes.
    DATA temp120 LIKE sy-tabix.
    DATA ls_t_end LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp121> LIKE LINE OF nodes.
    DATA temp122 LIKE sy-tabix.
    DATA lv_index TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-run.
      DATA ls_child LIKE LINE OF nodes.
      FIELD-SYMBOLS <temp123> LIKE LINE OF nodes.
      DATA temp124 LIKE sy-tabix.
        DATA temp96 TYPE i.
          FIELD-SYMBOLS <temp125> LIKE LINE OF nodes.
          DATA temp126 LIKE sy-tabix.
          FIELD-SYMBOLS <temp17> LIKE LINE OF nodes.
          DATA temp18 LIKE sy-tabix.
        DATA lv_rpr_end LIKE temp96.
      DATA temp97 TYPE zabapdoc_cl_adoc_docx_tpl=>ty_s_marker-run.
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
    temp116 = sy-tabix.
    READ TABLE nodes INDEX marker-run ASSIGNING <temp115>.
    sy-tabix = temp116.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_run = <temp115>.
    temp118 = sy-tabix.
    READ TABLE nodes INDEX ls_run-match ASSIGNING <temp117>.
    sy-tabix = temp118.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_run_end = <temp117>.
    temp120 = sy-tabix.
    READ TABLE nodes INDEX marker-t ASSIGNING <temp119>.
    sy-tabix = temp120.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_t = <temp119>.
    temp122 = sy-tabix.
    READ TABLE nodes INDEX ls_t-match ASSIGNING <temp121>.
    sy-tabix = temp122.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_t_end = <temp121>.

    " the run properties go with every piece
    lv_index = marker-run + 1.
    WHILE lv_index < ls_run-match.
      temp124 = sy-tabix.
      READ TABLE nodes INDEX lv_index ASSIGNING <temp123>.
      sy-tabix = temp124.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_child = <temp123>.
      IF ls_child-name = |{ prefix }rPr|.
        IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
          temp126 = sy-tabix.
          READ TABLE nodes INDEX ls_child-match ASSIGNING <temp125>.
          sy-tabix = temp126.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          temp18 = sy-tabix.
          READ TABLE nodes INDEX ls_child-match ASSIGNING <temp17>.
          sy-tabix = temp18.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          temp96 = <temp125>-offset + <temp17>-length.
        ELSE.
          temp96 = ls_child-offset + ls_child-length.
        ENDIF.
        lv_rpr_end = temp96.
        lv_rpr = substring( val = xml
                            off = ls_child-offset
                            len = lv_rpr_end - ls_child-offset ).
        EXIT.
      ENDIF.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
        temp97 = ls_child-match + 1.
      ELSE.
        temp97 = lv_index + 1.
      ENDIF.
      lv_index = temp97.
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

    TYPES temp4 TYPE STANDARD TABLE OF ty_s_change WITH DEFAULT KEY.
DATA lt_change TYPE temp4.
    DATA lv_result TYPE string.
    DATA lv_last   TYPE string.
    DATA lv_has    TYPE abap_bool.
    DATA lv_from   TYPE i.
    DATA lv_behind TYPE i.
    DATA lv_p TYPE string.
    DATA lv_tbl TYPE string.
    DATA lv_tr TYPE string.
    DATA lv_sdt TYPE string.
    DATA lv_empty_p TYPE string.
    DATA temp98 TYPE string_table.
    DATA temp127 LIKE LINE OF temp98.
    DATA temp128 LIKE LINE OF temp98.
    DATA lt_content LIKE temp98.
    DATA temp100 TYPE string_table.
    DATA temp129 LIKE LINE OF temp100.
    DATA temp130 LIKE LINE OF temp100.
    DATA temp131 LIKE LINE OF temp100.
    DATA temp132 LIKE LINE OF temp100.
    DATA temp133 LIKE LINE OF temp100.
    DATA lt_holder LIKE temp100.
      DATA lt_node TYPE zabapdoc_cl_adoc_docx_tpl=>ty_t_node.
      DATA ls_node LIKE LINE OF lt_node.
        DATA lv_index LIKE sy-tabix.
        DATA ls_end LIKE LINE OF lt_node.
        FIELD-SYMBOLS <temp134> LIKE LINE OF lt_node.
        DATA temp135 LIKE sy-tabix.
        DATA temp102 LIKE sy-subrc.
        DATA temp103 LIKE sy-tabix.
        DATA lv_child TYPE i.
          DATA ls_child LIKE LINE OF lt_node.
          FIELD-SYMBOLS <temp136> LIKE LINE OF lt_node.
          DATA temp137 LIKE sy-tabix.
            DATA temp104 LIKE sy-subrc.
            DATA temp105 LIKE sy-tabix.
          DATA temp106 TYPE i.
          DATA lv_row LIKE abap_false.
            DATA lv_parent LIKE ls_child-parent.
            DATA lv_above TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-name.
            FIELD-SYMBOLS <temp138> LIKE LINE OF lt_node.
            DATA temp139 LIKE sy-tabix.
              FIELD-SYMBOLS <temp107> LIKE LINE OF lt_node.
              DATA temp108 LIKE sy-tabix.
              FIELD-SYMBOLS <temp109> LIKE LINE OF lt_node.
              DATA temp110 LIKE sy-tabix.
            DATA temp111 TYPE ty_s_change.
          DATA temp112 TYPE ty_s_change.
      DATA ls_change LIKE LINE OF lt_change.

    result = xml.
    lv_p = |{ prefix }p|.
    lv_tbl = |{ prefix }tbl|.
    lv_tr = |{ prefix }tr|.
    lv_sdt = |{ prefix }sdt|.
    lv_empty_p = |<{ prefix }p/>|.
    " what may stand behind the last paragraph of a cell without being content:
    " the end of a bookmark, of a comment, of a permission ...
    CLEAR temp98.
    INSERT lv_p INTO TABLE temp98.
    INSERT lv_tbl INTO TABLE temp98.
    INSERT lv_sdt INTO TABLE temp98.
    temp127 = |{ prefix }customXml|.
    INSERT temp127 INTO TABLE temp98.
    temp128 = |{ prefix }altChunk|.
    INSERT temp128 INTO TABLE temp98.
    lt_content = temp98.
    CLEAR temp100.
    temp129 = |{ prefix }hdr|.
    INSERT temp129 INTO TABLE temp100.
    temp130 = |{ prefix }ftr|.
    INSERT temp130 INTO TABLE temp100.
    temp131 = |{ prefix }footnote|.
    INSERT temp131 INTO TABLE temp100.
    temp132 = |{ prefix }endnote|.
    INSERT temp132 INTO TABLE temp100.
    temp133 = |{ prefix }txbxContent|.
    INSERT temp133 INTO TABLE temp100.
    lt_holder = temp100.
    " again until nothing changes: the holder of a table that went may be empty then
    DO.
      lt_node = nodes( result ).
      CLEAR lt_change.
      lv_behind = 0.
      LOOP AT lt_node INTO ls_node WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
        lv_index = sy-tabix.
        temp135 = sy-tabix.
        READ TABLE lt_node INDEX ls_node-match ASSIGNING <temp134>.
        sy-tabix = temp135.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_end = <temp134>.
        IF ls_node-offset < lv_behind.
          " it goes with the table around it
          CONTINUE.
        ENDIF.
        IF ls_node-name <> lv_tbl AND ls_node-name <> |{ prefix }tc|.
          temp103 = sy-tabix.
          READ TABLE lt_holder WITH KEY table_line = ls_node-name TRANSPORTING NO FIELDS.
          temp102 = sy-subrc.
          sy-tabix = temp103.
        ENDIF.
        IF ls_node-name <> lv_tbl AND ls_node-name <> |{ prefix }tc|
            AND NOT temp102 = 0.
          CONTINUE.
        ENDIF.
        " the element children: the last one of content, and whether there is one
        CLEAR lv_last.
        lv_has = abap_false.
        lv_child = lv_index + 1.
        WHILE lv_child < ls_node-match.
          temp137 = sy-tabix.
          READ TABLE lt_node INDEX lv_child ASSIGNING <temp136>.
          sy-tabix = temp137.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          ls_child = <temp136>.
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
            temp105 = sy-tabix.
            READ TABLE lt_content WITH KEY table_line = ls_child-name TRANSPORTING NO FIELDS.
            temp104 = sy-subrc.
            sy-tabix = temp105.
            IF temp104 = 0.
              lv_last = ls_child-name.
            ENDIF.
            IF ls_child-name = lv_p OR ls_child-name = lv_tbl OR ls_child-name = lv_sdt.
              lv_has = abap_true.
            ENDIF.
          ENDIF.
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
            temp106 = ls_child-match + 1.
          ELSE.
            temp106 = lv_child + 1.
          ENDIF.
          lv_child = temp106.
        ENDWHILE.

        IF ls_node-name = lv_tbl.
          " its rows, also those in a content control: not those of a table in a cell
          lv_row = abap_false.
          LOOP AT lt_node INTO ls_child FROM lv_index + 1 TO ls_node-match
               WHERE name = lv_tr AND kind <> zabapdoc_cl_adoc_docx_pkg=>cs_kind-close.
            lv_parent = ls_child-parent.
            temp139 = sy-tabix.
            READ TABLE lt_node INDEX lv_parent ASSIGNING <temp138>.
            sy-tabix = temp139.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            lv_above = <temp138>-name.
            WHILE lv_above <> lv_tbl.
              temp108 = sy-tabix.
              READ TABLE lt_node INDEX lv_parent ASSIGNING <temp107>.
              sy-tabix = temp108.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              lv_parent = <temp107>-parent.
              temp110 = sy-tabix.
              READ TABLE lt_node INDEX lv_parent ASSIGNING <temp109>.
              sy-tabix = temp110.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              lv_above = <temp109>-name.
            ENDWHILE.
            IF lv_parent = lv_index.
              lv_row = abap_true.
              EXIT.
            ENDIF.
          ENDLOOP.
          IF lv_row = abap_false.
            " a table without a row
            lv_behind = ls_end-offset + ls_end-length.
            CLEAR temp111.
            temp111-from = ls_node-offset.
            temp111-to = lv_behind.
            INSERT temp111 INTO TABLE lt_change.
          ENDIF.
        ELSEIF ( ls_node-name = |{ prefix }tc| AND lv_last <> lv_p AND lv_last <> lv_sdt )
            OR ( ls_node-name <> |{ prefix }tc| AND lv_has = abap_false ).
          CLEAR temp112.
          temp112-from = ls_end-offset.
          temp112-to = ls_end-offset.
          temp112-text = lv_empty_p.
          INSERT temp112 INTO TABLE lt_change.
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
        FIELD-SYMBOLS <temp113> LIKE LINE OF lt_node.
        DATA temp114 LIKE sy-tabix.
        FIELD-SYMBOLS <temp115> LIKE LINE OF lt_node.
        DATA temp116 LIKE sy-tabix.
      FIELD-SYMBOLS <temp117> LIKE LINE OF lt_node.
      DATA temp118 LIKE sy-tabix.
      FIELD-SYMBOLS <temp140> LIKE LINE OF lt_node.
      DATA temp141 LIKE sy-tabix.
      DATA ls_open LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp142> LIKE LINE OF lt_node.
      DATA temp143 LIKE sy-tabix.
      DATA ls_close LIKE LINE OF lt_node.
      FIELD-SYMBOLS <temp144> LIKE LINE OF lt_node.
      DATA temp145 LIKE sy-tabix.
      DATA lv_run LIKE ls_open-parent.
      DATA lv_only LIKE abap_false.
      FIELD-SYMBOLS <temp119> LIKE LINE OF lt_node.
      DATA temp120 LIKE sy-tabix.
      FIELD-SYMBOLS <temp146> LIKE LINE OF lt_node.
      DATA temp147 LIKE sy-tabix.
        DATA lv_child TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-parent.
        DATA lv_run_end TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-match.
        FIELD-SYMBOLS <temp148> LIKE LINE OF lt_node.
        DATA temp149 LIKE sy-tabix.
          DATA ls_child LIKE LINE OF lt_node.
          FIELD-SYMBOLS <temp150> LIKE LINE OF lt_node.
          DATA temp151 LIKE sy-tabix.
          DATA temp121 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-parent.
      DATA lr_value TYPE REF TO data.
      FIELD-SYMBOLS <image> TYPE data.
      DATA lv_new TYPE string.
        DATA lv_id TYPE string.
        DATA lv_at TYPE i.
          DATA lv_quote TYPE string.
          DATA lv_end TYPE i.
        FIELD-SYMBOLS <temp122> LIKE LINE OF lt_node.
        DATA temp123 LIKE sy-tabix.
        FIELD-SYMBOLS <temp124> LIKE LINE OF lt_node.
        DATA temp125 LIKE sy-tabix.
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
        temp114 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp113>.
        sy-tabix = temp114.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        IF <temp113>-name = lv_drawing.
          EXIT.
        ENDIF.
        temp116 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp115>.
        sy-tabix = temp116.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_parent = <temp115>-parent.
      ENDWHILE.
      IF NOT ( lv_parent = 0 ).
        temp118 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp117>.
        sy-tabix = temp118.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF NOT ( lv_parent = 0 ) AND NOT ( <temp117>-match = 0 ).
        temp141 = sy-tabix.
        READ TABLE lt_node INDEX lv_parent ASSIGNING <temp140>.
        sy-tabix = temp141.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_parent = 0 OR <temp117>-match = 0 OR <temp140>-offset < lv_from.
        CONTINUE.
      ENDIF.
      temp143 = sy-tabix.
      READ TABLE lt_node INDEX lv_parent ASSIGNING <temp142>.
      sy-tabix = temp143.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_open = <temp142>.
      temp145 = sy-tabix.
      READ TABLE lt_node INDEX ls_open-match ASSIGNING <temp144>.
      sy-tabix = temp145.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_close = <temp144>.
      " the run that holds nothing but the drawing goes with it when the picture goes
      lv_run = ls_open-parent.
      lv_only = abap_false.
      IF lv_run > 0.
        temp120 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp119>.
        sy-tabix = temp120.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_run > 0 AND <temp119>-name = |{ prefix }r|.
        temp147 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp146>.
        sy-tabix = temp147.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
      ENDIF.
      IF lv_run > 0 AND <temp119>-name = |{ prefix }r| AND <temp146>-match > 0.
        lv_only = abap_true.
        lv_child = lv_run + 1.
        temp149 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp148>.
        sy-tabix = temp149.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_run_end = <temp148>-match.
        WHILE lv_child < lv_run_end.
          temp151 = sy-tabix.
          READ TABLE lt_node INDEX lv_child ASSIGNING <temp150>.
          sy-tabix = temp151.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          ls_child = <temp150>.
          IF lv_child <> lv_parent AND ls_child-name <> |{ prefix }rPr|.
            lv_only = abap_false.
          ENDIF.
          IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
            temp121 = ls_child-match + 1.
          ELSE.
            temp121 = lv_child + 1.
          ENDIF.
          lv_child = temp121.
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
        lv_id = add_image( <image> ).
        IF lv_id IS INITIAL.
          report( lv_descr ).
          CONTINUE.
        ENDIF.
        " the drawing with the alternative text emptied and the new image
        lv_new = substring( val = xml
                            off = ls_open-offset
                            len = ls_close-offset + ls_close-length - ls_open-offset ).
        lv_new = replace( val  = lv_new
                          sub  = lv_tag
                          with = set_attr( tag   = lv_tag
                                           name  = `descr`
                                           value = `` ) ).
        lv_at = 0.
        DO.
          lv_at = find( val = lv_new
                        sub = `:embed=`
                        off = lv_at ).
          IF lv_at < 0.
            EXIT.
          ENDIF.
          lv_quote = substring( val = lv_new
                                      off = lv_at + 7
                                      len = 1 ).
          lv_end = find( val = lv_new
                               sub = lv_quote
                               off = lv_at + 8 ).
          IF lv_end < 0.
            EXIT.
          ENDIF.
          lv_new = substring( val = lv_new
                              len = lv_at + 8 ) && lv_id && substring( val = lv_new
                                                                       off = lv_end ).
          lv_at = lv_at + 8 + strlen( lv_id ).
        ENDDO.
      ENDIF.
      IF lv_new IS INITIAL AND lv_only = abap_true.
        temp123 = sy-tabix.
        READ TABLE lt_node INDEX lv_run ASSIGNING <temp122>.
        sy-tabix = temp123.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_open = <temp122>.
        temp125 = sy-tabix.
        READ TABLE lt_node INDEX ls_open-match ASSIGNING <temp124>.
        sy-tabix = temp125.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        ls_close = <temp124>.
      ENDIF.
      result = result && substring( val = xml
                                    off = lv_from
                                    len = ls_open-offset - lv_from ) && lv_new.
      lv_from = ls_close-offset + ls_close-length.
    ENDLOOP.
    result = result && substring( val = xml
                                  off = lv_from ).

  ENDMETHOD.

  METHOD add_image.

    DATA lv_number TYPE i.
    DATA lv_name   TYPE string.

    DATA lv_type TYPE string.
    DATA temp126 TYPE string.
    DATA lv_extension LIKE temp126.
    DATA lv_slash TYPE i.
    DATA temp127 TYPE string.
    DATA lv_folder LIKE temp127.
    lv_type = image_type( content ).
    IF lv_type IS INITIAL OR mo_pkg IS NOT BOUND.
      RETURN.
    ENDIF.
    IF lv_type = `image/png`.
      temp126 = `png`.
    ELSE.
      temp126 = `jpeg`.
    ENDIF.
    lv_extension = temp126.
    " beside the part, under media/, a name the package does not have yet
    lv_slash = find( val = mv_part
                           sub = `/`
                           occ = -1 ).
    IF lv_slash >= 0.
      temp127 = substring( val = mv_part
len = lv_slash + 1 ).
    ELSE.
      CLEAR temp127.
    ENDIF.
    lv_folder = temp127.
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
    DATA temp128 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp128.
      DATA lv_start TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_tag-offset.
      DATA lv_end TYPE i.
    lv_xml = images( xml      = xml
                           prefix   = prefix
                           contexts = contexts ).
    lv_t = |{ prefix }t|.
    lv_close = |</{ lv_t }>|.
    temp128 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ).
    LOOP AT temp128 INTO ls_tag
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
    DATA temp7 TYPE xsdboolean.
    lv_text = condense( |{ val }| ).
    temp7 = boolc( strlen( lv_text ) = len AND lv_text CO `0123456789` ).
    result = temp7.

  ENDMETHOD.

  METHOD component.

    FIELD-SYMBOLS <node> TYPE any.

    DATA lv_path TYPE string.
    TYPES temp5 TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
DATA lt_part TYPE temp5.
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
        DATA temp129 TYPE abap_attrdescr_tab.
        FIELD-SYMBOLS <attribute> LIKE LINE OF temp129.

    IF name IS INITIAL.
      RETURN.
    ENDIF.
    CASE zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( node ).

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
        temp129 = zabapdoc_cl_adoc_docx_context=>rtti_get_t_attri_by_oref( lo_object ).
        LOOP AT temp129 ASSIGNING <attribute>
             WHERE name = name.
          IF <attribute>-visibility = zabapdoc_cl_adoc_docx_context=>cv_objectdescr_public
              AND <attribute>-is_class = abap_false AND <attribute>-is_constant = abap_false.
            ASSIGN lo_object->(name) TO <component>.
          ENDIF.
        ENDLOOP.

    ENDCASE.

    IF <component> IS ASSIGNED.
      GET REFERENCE OF <component> INTO result.
    ENDIF.

  ENDMETHOD.

  METHOD as_text.

    DATA lv_text TYPE string.
    TYPES temp6 TYPE STANDARD TABLE OF string WITH DEFAULT KEY.
DATA lt_line TYPE temp6.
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

  ENDMETHOD.

  METHOD join.

    DATA lv_depth TYPE i.
    DATA lv_start TYPE i.
    DATA lv_from  TYPE i.
    DATA lv_next  TYPE string.

    DATA lv_prefix TYPE string.
    DATA lv_p TYPE string.
    DATA temp130 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA ls_tag LIKE LINE OF temp130.
        DATA lv_end TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_tag-offset.
        DATA lv_piece TYPE string.
    lv_prefix = prefix( xml ).

    " paragraph by paragraph first: runs join with their siblings, and those
    " stand in one paragraph - a part of many placeholders is then not read
    " anew for each of them. The paragraph of a text box goes with the one
    " around it
    lv_p = |{ lv_prefix }p|.
    temp130 = zabapdoc_cl_adoc_docx_pkg=>xml_tags( xml ).
    LOOP AT temp130 INTO ls_tag WHERE name = lv_p.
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
      DATA temp131 TYPE i.
      DATA lv_end LIKE temp131.
        DATA temp132 TYPE ty_s_node.
        DATA ls_child LIKE temp132.
          FIELD-SYMBOLS <temp133> LIKE LINE OF lt_node.
          DATA temp134 LIKE sy-tabix.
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
            FIELD-SYMBOLS <temp152> LIKE LINE OF lt_chain.
            DATA temp153 LIKE sy-tabix.
            DATA ls_last LIKE LINE OF lt_chain.
            FIELD-SYMBOLS <temp154> LIKE LINE OF lt_chain.
            DATA temp155 LIKE sy-tabix.
            DATA lv_start_of_last TYPE i.
            DATA lv_start_of_first TYPE i.
            DATA lv_new_first TYPE string.
            DATA lv_rest_of_last TYPE string.
            DATA ls_t_open LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp156> LIKE LINE OF lt_node.
            DATA temp157 LIKE sy-tabix.
            DATA ls_t_close LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp158> LIKE LINE OF lt_node.
            DATA temp159 LIKE sy-tabix.
            DATA ls_last_run LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp160> LIKE LINE OF lt_node.
            DATA temp161 LIKE sy-tabix.
            DATA ls_last_end LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp162> LIKE LINE OF lt_node.
            DATA temp163 LIKE sy-tabix.
            DATA lv_tail TYPE string.
              DATA ls_last_t_open LIKE LINE OF lt_node.
              FIELD-SYMBOLS <temp164> LIKE LINE OF lt_node.
              DATA temp165 LIKE sy-tabix.
              DATA ls_last_t_close LIKE LINE OF lt_node.
              FIELD-SYMBOLS <temp166> LIKE LINE OF lt_node.
              DATA temp167 LIKE sy-tabix.
            DATA ls_first_end LIKE LINE OF lt_node.
            FIELD-SYMBOLS <temp168> LIKE LINE OF lt_node.
            DATA temp169 LIKE sy-tabix.
            FIELD-SYMBOLS <temp19> LIKE LINE OF lt_node.
            DATA temp20 LIKE sy-tabix.

    result = xml.
    lt_node = nodes( xml ).
    lv_r = |{ prefix }r|.
    lv_proof = |{ prefix }proofErr|.

    LOOP AT lt_node INTO ls_parent WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      lv_parent = sy-tabix.
      " the children of the element: chains of runs of text with nothing
      " but proofing marks between them
      CLEAR lt_chain.
      lv_index = lv_parent + 1.
      IF ls_parent-match > 0.
        temp131 = ls_parent-match.
      ELSE.
        temp131 = lines( lt_node ) + 1.
      ENDIF.
      lv_end = temp131.
      WHILE lv_index <= lv_end.
        CLEAR temp132.
        ls_child = temp132.
        IF lv_index < lv_end.
          temp134 = sy-tabix.
          READ TABLE lt_node INDEX lv_index ASSIGNING <temp133>.
          sy-tabix = temp134.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          ls_child = <temp133>.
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
        ELSEIF lv_index < lv_end AND ls_child-name = lv_proof.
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
            " last run stays in it; the runs between and the proofing marks go
            temp153 = sy-tabix.
            READ TABLE lt_chain INDEX lv_first ASSIGNING <temp152>.
            sy-tabix = temp153.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_first = <temp152>.
            temp155 = sy-tabix.
            READ TABLE lt_chain INDEX lv_last ASSIGNING <temp154>.
            sy-tabix = temp155.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_last = <temp154>.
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

            temp157 = sy-tabix.
            READ TABLE lt_node INDEX ls_first-t_open ASSIGNING <temp156>.
            sy-tabix = temp157.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_t_open = <temp156>.
            temp159 = sy-tabix.
            READ TABLE lt_node INDEX ls_first-t_close ASSIGNING <temp158>.
            sy-tabix = temp159.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_t_close = <temp158>.
            temp161 = sy-tabix.
            READ TABLE lt_node INDEX ls_last-run ASSIGNING <temp160>.
            sy-tabix = temp161.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_last_run = <temp160>.
            temp163 = sy-tabix.
            READ TABLE lt_node INDEX ls_last_run-match ASSIGNING <temp162>.
            sy-tabix = temp163.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_last_end = <temp162>.
            " what stands behind the first run up to the end of the last one
            lv_tail = ``.
            IF lv_rest_of_last IS NOT INITIAL.
              temp165 = sy-tabix.
              READ TABLE lt_node INDEX ls_last-t_open ASSIGNING <temp164>.
              sy-tabix = temp165.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              ls_last_t_open = <temp164>.
              temp167 = sy-tabix.
              READ TABLE lt_node INDEX ls_last-t_close ASSIGNING <temp166>.
              sy-tabix = temp167.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              ls_last_t_close = <temp166>.
              lv_tail = substring( val = xml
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
            temp169 = sy-tabix.
            temp20 = sy-tabix.
            READ TABLE lt_node INDEX ls_first-run ASSIGNING <temp19>.
            sy-tabix = temp20.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            READ TABLE lt_node INDEX <temp19>-match ASSIGNING <temp168>.
            sy-tabix = temp169.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            ls_first_end = <temp168>.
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

  METHOD text_run.

    DATA lv_count TYPE i.
    DATA ls_run LIKE LINE OF nodes.
    FIELD-SYMBOLS <temp170> LIKE LINE OF nodes.
    DATA temp171 LIKE sy-tabix.
    DATA lv_index TYPE i.
      DATA ls_child LIKE LINE OF nodes.
      FIELD-SYMBOLS <temp172> LIKE LINE OF nodes.
      DATA temp173 LIKE sy-tabix.
        FIELD-SYMBOLS <temp135> LIKE LINE OF nodes.
        DATA temp136 LIKE sy-tabix.
      DATA temp137 TYPE i.
    DATA temp8 TYPE xsdboolean.

    CLEAR result.
    is_text = abap_false.
    temp171 = sy-tabix.
    READ TABLE nodes INDEX run ASSIGNING <temp170>.
    sy-tabix = temp171.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_run = <temp170>.
    IF ls_run-match = 0.
      RETURN.
    ENDIF.
    result-run = run.
    lv_index = run + 1.
    WHILE lv_index < ls_run-match.
      temp173 = sy-tabix.
      READ TABLE nodes INDEX lv_index ASSIGNING <temp172>.
      sy-tabix = temp173.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_child = <temp172>.
      IF ls_child-name = |{ prefix }t| AND ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
        lv_count = lv_count + 1.
        result-t_open = lv_index.
        result-t_close = ls_child-match.
        IF result-t_close = 0.
          RETURN.
        ENDIF.
        temp136 = sy-tabix.
        READ TABLE nodes INDEX result-t_close ASSIGNING <temp135>.
        sy-tabix = temp136.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        result-text = substring( val = xml
                                 off = ls_child-offset + ls_child-length
                                 len = <temp135>-offset - ls_child-offset - ls_child-length ).
      ELSEIF ls_child-name <> |{ prefix }rPr| AND ls_child-name <> |{ prefix }lastRenderedPageBreak|.
        " a tab, a break, a drawing, a field: no run of text
        RETURN.
      ENDIF.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
        temp137 = ls_child-match + 1.
      ELSE.
        temp137 = lv_index + 1.
      ENDIF.
      lv_index = temp137.
    ENDWHILE.
    temp8 = boolc( lv_count = 1 ).
    is_text = temp8.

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
    DATA temp138 TYPE string.
    DATA lv_name LIKE temp138.
    DATA temp139 TYPE string.
    DATA lv_format LIKE temp139.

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
      temp138 = lv_inner.
    ELSE.
      temp138 = substring( val = lv_inner
len = lv_colon ).
    ENDIF.
    lv_name = temp138.
    IF lv_colon >= 0.
      temp139 = substring( val = lv_inner
off = lv_colon ).
    ELSE.
      CLEAR temp139.
    ENDIF.
    lv_format = temp139.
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
