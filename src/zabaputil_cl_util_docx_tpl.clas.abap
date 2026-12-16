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
