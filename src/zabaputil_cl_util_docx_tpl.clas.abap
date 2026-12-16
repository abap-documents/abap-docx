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
"! The class works on the text of the XML: it changes the document where a
"! placeholder is and keeps everything else as it came in - an element or an
"! attribute it does not know goes into the result unchanged.
CLASS zabaputil_cl_util_docx_tpl DEFINITION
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
      END OF cs_rel.

    "! Fills a template.
    "! @parameter template | the document with the placeholders
    "! @parameter data     | a structure, or an object whose public attributes are the values
    "! @parameter result   | the filled template: document( ) is the result
    "! @raising zabaputil_cx_util_docx_error | the template is no document of WordprocessingML
    CLASS-METHODS fill
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_tpl
      RAISING
        zabaputil_cx_util_docx_error.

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
    "! @raising zabaputil_cx_util_docx_error | a tag of the XML is not closed
    CLASS-METHODS join
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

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
    TYPES ty_t_context TYPE STANDARD TABLE OF REF TO data WITH EMPTY KEY.

    DATA mv_document TYPE xstring.
    DATA mt_missing TYPE string_table.

    "! Lists a placeholder that was not replaced, once
    METHODS report
      IMPORTING
        !placeholder TYPE string.

    "! A part filled: its placeholders joined, then the values put in
    METHODS part
      IMPORTING
        !xml          TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

    "! The XML with the values of the placeholders in the text of every w:t
    METHODS values
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
        !contexts     TYPE ty_t_context
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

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

    TYPES:
      "! A tag with its place in the tree
      BEGIN OF ty_s_node,
        offset TYPE i,
        length TYPE i,
        name   TYPE string,
        kind   TYPE string,
        "! for an open tag the index of its close tag, for a close tag that of its open tag; 0 if none
        match  TYPE i,
        "! the index of the open tag of the element it stands in; 0 at the top
        parent TYPE i,
      END OF ty_s_node,
      ty_t_node TYPE STANDARD TABLE OF ty_s_node WITH EMPTY KEY.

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
        VALUE(result) TYPE ty_t_node
      RAISING
        zabaputil_cx_util_docx_error.

    "! The prefix bound to the namespace of WordprocessingML, with its colon: w:
    CLASS-METHODS prefix
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

    "! The XML with the pieces of one placeholder joined; unchanged when there is none to join
    CLASS-METHODS join_one
      IMPORTING
        !xml          TYPE string
        !prefix       TYPE string
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

    "! The run as a run of text, when it is one
    CLASS-METHODS text_run
      IMPORTING
        !xml          TYPE string
        !nodes        TYPE ty_t_node
        !run          TYPE i
        !prefix       TYPE string
      EXPORTING
        !result       TYPE ty_s_text_run
        !is_text      TYPE abap_bool.

    "! The open tag of a w:t with xml:space="preserve"
    CLASS-METHODS preserve
      IMPORTING
        !tag          TYPE string
      RETURNING
        VALUE(result) TYPE string.

ENDCLASS.


CLASS zabaputil_cl_util_docx_tpl IMPLEMENTATION.

  METHOD fill.

    DATA lv_main TYPE string.

    DATA(lo_pkg) = zabaputil_cl_util_docx_pkg=>load( template ).
    LOOP AT lo_pkg->rels( ) INTO DATA(ls_rel) WHERE type = cs_rel-office_document AND external = abap_false.
      lv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF lv_main IS INITIAL OR lo_pkg->has( lv_main ) = abap_false.
      RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
        EXPORTING
          val = `DOCX_TEMPLATE - the package has no main document`.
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
    DATA(lt_context) = VALUE ty_t_context( ( REF #( data ) ) ).
    LOOP AT lt_part INTO DATA(lv_part).
      DATA(lv_xml) = lo_pkg->get_text( lv_part ).
      DATA(lv_filled) = result->part( xml      = lv_xml
                                      contexts = lt_context ).
      IF lv_filled <> lv_xml.
        lo_pkg->set_text( name = lv_part
                          text = lv_filled ).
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

    IF NOT line_exists( mt_missing[ table_line = placeholder ] ).
      INSERT placeholder INTO TABLE mt_missing.
    ENDIF.

  ENDMETHOD.

  METHOD part.

    DATA(lv_prefix) = prefix( xml ).
    result = values( xml      = join( xml )
                     prefix   = lv_prefix
                     contexts = contexts ).

  ENDMETHOD.

  METHOD values.

    DATA lv_from    TYPE i.
    DATA lv_text    TYPE string.
    DATA lv_changed TYPE abap_bool.

    DATA(lv_t) = |{ prefix }t|.
    DATA(lv_close) = |</{ lv_t }>|.
    LOOP AT zabaputil_cl_util_docx_pkg=>xml_tags( xml ) INTO DATA(ls_tag)
         WHERE kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND name = lv_t.
      IF ls_tag-offset < lv_from.
        CONTINUE.
      ENDIF.
      " a w:t holds text only: its end is the next close tag
      DATA(lv_start) = ls_tag-offset + ls_tag-length.
      DATA(lv_end) = find( val = xml
                           sub = lv_close
                           off = lv_start ).
      IF lv_end < 0.
        CONTINUE.
      ENDIF.
      text_values( EXPORTING text     = substring( val = xml
                                                   off = lv_start
                                                   len = lv_end - lv_start )
                             prefix   = prefix
                             contexts = contexts
                   IMPORTING result   = lv_text
                             changed  = lv_changed ).
      IF lv_changed = abap_false.
        CONTINUE.
      ENDIF.
      result = result && substring( val = xml
                                    off = lv_from
                                    len = ls_tag-offset - lv_from )
            && preserve( substring( val = xml
                                    off = ls_tag-offset
                                    len = ls_tag-length ) )
            && lv_text.
      lv_from = lv_end.
    ENDLOOP.
    result = result && substring( val = xml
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
      " a marker of a repeat or a condition is no value
      IF is_placeholder( lv_placeholder ) = abap_false OR lv_placeholder+1(1) CA `#?!/`.
        lv_at = lv_open + 1.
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

    DATA lv_path   TYPE string.
    DATA lv_format TYPE string.
    DATA lv_option TYPE string.

    FIELD-SYMBOLS <node> TYPE any.

    CLEAR text.
    found = abap_false.
    SPLIT name AT `:` INTO lv_path lv_format lv_option.

    " the innermost data first
    DATA(lv_index) = lines( contexts ).
    WHILE lv_index > 0.
      " in two steps: the downport makes READ TABLE ... ASSIGNING of
      " ASSIGN table[ i ]->*, which assigns the reference, not the data
      DATA(lr_context) = contexts[ lv_index ].
      ASSIGN lr_context->* TO <node>.
      DATA(lr_value) = component( data = <node>
                                  path = lv_path ).
      IF lr_value IS BOUND.
        EXIT.
      ENDIF.
      lv_index = lv_index - 1.
    ENDWHILE.
    IF lr_value IS NOT BOUND.
      RETURN.
    ENDIF.

    ASSIGN lr_value->* TO <node>.
    " a structure, a table or a reference is no text
    DATA(lv_kind) = zabaputil_cl_util_docx_context=>rtti_get_type_kind( <node> ).
    IF lv_kind = `u` OR lv_kind = `v` OR lv_kind = `h` OR lv_kind = `l` OR lv_kind = `r`.
      RETURN.
    ENDIF.

    lv_option = condense( lv_option ).
    CASE to_lower( condense( lv_format ) ).

      WHEN ``.
        text = |{ <node> }|.

      WHEN `date`.
        " a date in a text or a number field is a date all the same, if it is
        " one: eight digits
        DATA lv_date TYPE d.
        IF lv_kind <> `D` AND <node> IS NOT INITIAL AND is_digits( val = <node>
                                                                   len = 8 ) = abap_false.
          RETURN.
        ENDIF.
        lv_date = <node>.
        text = zabaputil_cl_util_docx_context=>conv_get_text_by_user( lv_date ).

      WHEN `time`.
        DATA lv_time TYPE t.
        IF lv_kind <> `T` AND is_digits( val = <node>
                                         len = 6 ) = abap_false.
          RETURN.
        ENDIF.
        lv_time = <node>.
        text = zabaputil_cl_util_docx_context=>conv_get_text_by_user( lv_time ).

      WHEN `number`.
        DATA lv_decimals TYPE i.
        lv_decimals = -1.
        IF lv_option IS NOT INITIAL.
          IF NOT lv_option CO `0123456789` OR strlen( lv_option ) > 2.
            RETURN.
          ENDIF.
          lv_decimals = lv_option.
        ENDIF.
        text = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = <node>
                                                                     decimals = lv_decimals ).

      WHEN `amount`.
        DATA(lv_currency) = option_value( option   = lv_option
                                          contexts = contexts ).
        text = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = <node>
                                                                     currency = lv_currency ).
        IF lv_currency IS NOT INITIAL AND text IS NOT INITIAL.
          text = |{ text } { lv_currency }|.
        ENDIF.

      WHEN `quantity`.
        DATA(lv_unit) = option_value( option   = lv_option
                                      contexts = contexts ).
        text = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val  = <node>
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
    CASE zabaputil_cl_util_docx_context=>rtti_get_type_kind( node ).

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
        LOOP AT zabaputil_cl_util_docx_context=>rtti_get_t_attri_by_oref( lo_object ) ASSIGNING FIELD-SYMBOL(<attribute>)
             WHERE name = name.
          IF <attribute>-visibility = zabaputil_cl_util_docx_context=>cv_objectdescr_public
              AND <attribute>-is_class = abap_false AND <attribute>-is_constant = abap_false.
            ASSIGN lo_object->(name) TO <component>.
          ENDIF.
        ENDLOOP.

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
      result = result && zabaputil_cl_util_docx_context=>c_escape_xml( lv_line ).
    ENDLOOP.
    " SPLIT leaves out an empty last line: a break at the end is a break all the same
    IF strlen( lv_text ) > 0 AND substring( val = lv_text
                                            off = strlen( lv_text ) - 1 ) = |\n|.
      result = |{ result }</{ prefix }t><{ prefix }br/><{ prefix }t xml:space="preserve">|.
    ENDIF.

  ENDMETHOD.

  METHOD join.

    DATA(lv_prefix) = prefix( xml ).
    result = xml.
    " one placeholder at a time: each join removes a run at least
    DO.
      DATA(lv_next) = join_one( xml    = result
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
    DATA(lv_p) = |{ prefix }p|.
    DATA(lv_r) = |{ prefix }r|.
    DATA(lv_proof) = |{ prefix }proofErr|.

    LOOP AT lt_node INTO DATA(ls_parent) WHERE kind = zabaputil_cl_util_docx_pkg=>cs_kind-open.
      DATA(lv_parent) = sy-tabix.
      " the children of the element: chains of runs of text with nothing
      " but proofing marks between them
      CLEAR lt_chain.
      DATA(lv_index) = lv_parent + 1.
      DATA(lv_end) = COND i( WHEN ls_parent-match > 0 THEN ls_parent-match ELSE lines( lt_node ) + 1 ).
      WHILE lv_index <= lv_end.
        DATA(ls_child) = VALUE ty_s_node( ).
        IF lv_index < lv_end.
          ls_child = lt_node[ lv_index ].
        ENDIF.
        DATA(lv_breaks) = abap_true.
        IF lv_index < lv_end AND ls_child-name = lv_r AND ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open.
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
            " last run stays in it; the runs between and the proofing marks go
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
            DATA(lv_after_first) = ls_t_close-offset.
            " what stands behind the first run up to the end of the last one
            DATA(lv_tail) = ``.
            IF lv_rest_of_last IS NOT INITIAL.
              DATA(ls_last_t_open) = lt_node[ ls_last-t_open ].
              DATA(ls_last_t_close) = lt_node[ ls_last-t_close ].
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
            DATA(ls_first_end) = lt_node[ lt_node[ ls_first-run ]-match ].
            result = substring( val = xml
                                len = ls_t_open-offset )
                  && preserve( substring( val = xml
                                          off = ls_t_open-offset
                                          len = ls_t_open-length ) )
                  && lv_new_first
                  && substring( val = xml
                                off = lv_after_first
                                len = ls_first_end-offset + ls_first_end-length - lv_after_first )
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
        IF lv_index < lv_end AND ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND ls_child-match > 0.
          lv_index = ls_child-match + 1.
        ELSE.
          lv_index = lv_index + 1.
        ENDIF.
      ENDWHILE.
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
      IF ls_child-name = |{ prefix }t| AND ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open.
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
      lv_index = COND #( WHEN ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND ls_child-match > 0
                         THEN ls_child-match + 1
                         ELSE lv_index + 1 ).
    ENDWHILE.
    is_text = xsdbool( lv_count = 1 ).

  ENDMETHOD.

  METHOD preserve.

    IF zabaputil_cl_util_docx_pkg=>xml_attr( tag  = tag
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
    IF lv_name IS INITIAL OR NOT lv_name(1) CO lc_first OR NOT lv_name CO lc_name.
      RETURN.
    ENDIF.
    IF lv_format IS NOT INITIAL AND NOT lv_format CO lc_format.
      RETURN.
    ENDIF.
    result = abap_true.

  ENDMETHOD.

  METHOD nodes.

    DATA lt_stack TYPE STANDARD TABLE OF i WITH EMPTY KEY.

    LOOP AT zabaputil_cl_util_docx_pkg=>xml_tags( xml ) INTO DATA(ls_tag).
      DATA(lv_index) = sy-tabix.
      DATA(ls_node) = VALUE ty_s_node( offset = ls_tag-offset
                                       length = ls_tag-length
                                       name   = ls_tag-name
                                       kind   = ls_tag-kind
                                       parent = COND #( WHEN lt_stack IS NOT INITIAL
                                                        THEN lt_stack[ lines( lt_stack ) ] ) ).
      CASE ls_tag-kind.
        WHEN zabaputil_cl_util_docx_pkg=>cs_kind-open.
          INSERT lv_index INTO TABLE lt_stack.
        WHEN zabaputil_cl_util_docx_pkg=>cs_kind-close.
          IF lt_stack IS NOT INITIAL AND result[ lt_stack[ lines( lt_stack ) ] ]-name = ls_tag-name.
            DATA(lv_open) = lt_stack[ lines( lt_stack ) ].
            DELETE lt_stack INDEX lines( lt_stack ).
            ls_node-match = lv_open.
            ls_node-parent = result[ lv_open ]-parent.
            result[ lv_open ]-match = lv_index.
          ENDIF.
      ENDCASE.
      INSERT ls_node INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD prefix.

    " the root, when it declares the namespace; w: for a fragment
    result = `w:`.
    LOOP AT zabaputil_cl_util_docx_pkg=>xml_tags( xml ) INTO DATA(ls_tag)
         WHERE kind = zabaputil_cl_util_docx_pkg=>cs_kind-open OR kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty.
      DATA(lv_tag) = substring( val = xml
                                off = ls_tag-offset
                                len = ls_tag-length ).
      IF find( val = lv_tag
               sub = ns_main ) < 0.
        RETURN.
      ENDIF.
      " xmlns:w="..." or xmlns="..."
      DATA(lv_at) = 0.
      DO.
        lv_at = find( val = lv_tag
                      sub = `xmlns`
                      off = lv_at ).
        IF lv_at < 0.
          EXIT.
        ENDIF.
        DATA(lv_equal) = find( val = lv_tag
                               sub = `=`
                               off = lv_at ).
        DATA(lv_name) = condense( substring( val = lv_tag
                                             off = lv_at
                                             len = lv_equal - lv_at ) ).
        IF zabaputil_cl_util_docx_pkg=>xml_attr( tag  = lv_tag
                                                 name = lv_name ) = ns_main.
          result = COND #( WHEN lv_name = `xmlns` THEN ``
                           ELSE substring( val = lv_name
                                           off = 6 ) && `:` ).
          RETURN.
        ENDIF.
        lv_at = lv_equal.
      ENDDO.
      RETURN.
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
