"! <p class="shorttext synchronized">docx - read a document</p>
"! What is in a document: the text of its paragraphs with their styles.
"!
"! The paragraphs of the body are those that stand in the body itself, also
"! inside a content control (w:sdt) of the body - not those of tables
"! (see tables( )), of text boxes, headers or notes. The text of a
"! paragraph is the text of its runs, also of those in a hyperlink or a
"! field; a tab is a tab character, a break a line feed, a hyphen that does
"! not break a hyphen. What a revision deleted or moved away is no text.
"!
"! tables( ) gives the tables of the body as rows of cells of text; the
"! text of a cell is that of its paragraphs, a line feed between two. A
"! cell merged across columns (w:gridSpan) gives its text once and an
"! empty cell for every further column; a cell that continues a merge
"! down the rows (w:vMerge) is empty. A table in a cell is no part of the
"! text of the cell.
"!
"! placeholders( ) lists what a template asks of its data: the names in its
"! main document, headers, footers and notes, after the pieces of each are
"! joined as zabapdoc_cl_adoc_docx_tpl=>join( ) joins them.
"!
"! properties( ) reads the core properties of the package (ECMA-376 Part 2,
"! 8.2): title, author, created and changed.
CLASS zabapdoc_cl_adoc_docx_reader DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.

    TYPES:
      "! A paragraph of the body
      BEGIN OF ty_s_paragraph,
        "! its text
        text  TYPE string,
        "! the name of its style as styles.xml gives it: Title, heading 1, Normal
        style TYPE string,
      END OF ty_s_paragraph,
      ty_t_paragraph TYPE STANDARD TABLE OF ty_s_paragraph WITH EMPTY KEY.

    "! A row of a table: its cells
    TYPES ty_t_row TYPE string_table.
    "! A table: its rows
    TYPES ty_t_table TYPE STANDARD TABLE OF ty_t_row WITH EMPTY KEY.
    "! The tables of a document
    TYPES ty_t_tables TYPE STANDARD TABLE OF ty_t_table WITH EMPTY KEY.

    TYPES:
      "! A name a template uses
      BEGIN OF ty_s_placeholder,
        "! the name as it is written: CUSTOMER-NAME, T_ITEMS
        name   TYPE string,
        "! what follows the name behind a colon: amount:WAERS; empty for none
        format TYPE string,
        "! value, repeat, condition or image - see cs_placeholder
        kind   TYPE string,
        "! for a name inside a repeat: the name of the table of the innermost repeat
        table  TYPE string,
      END OF ty_s_placeholder,
      ty_t_placeholder TYPE STANDARD TABLE OF ty_s_placeholder WITH EMPTY KEY.

    CONSTANTS:
      "! The kinds of a placeholder
      BEGIN OF cs_placeholder,
        "! {NAME}, {NAME:format}
        value     TYPE string VALUE `value`,
        "! {#NAME} ... {/NAME}
        repeat    TYPE string VALUE `repeat`,
        "! {?NAME} ... {/NAME}, {!NAME} ... {/NAME}
        condition TYPE string VALUE `condition`,
        "! a picture with the alternative text {NAME}
        image     TYPE string VALUE `image`,
      END OF cs_placeholder.

    TYPES:
      "! The core properties of a document
      BEGIN OF ty_s_properties,
        "! dc:title
        title   TYPE string,
        "! dc:creator
        author  TYPE string,
        "! dcterms:created, UTC
        created TYPE timestamp,
        "! dcterms:modified, UTC
        changed TYPE timestamp,
      END OF ty_s_properties.

    CONSTANTS:
      "! The core properties (ECMA-376 Part 2, 8.2 and Annex E)
      BEGIN OF cs_core,
        relationship TYPE string VALUE `http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties`,
        content_type TYPE string VALUE `application/vnd.openxmlformats-package.core-properties+xml`,
        namespace    TYPE string VALUE `http://schemas.openxmlformats.org/package/2006/metadata/core-properties`,
        dc           TYPE string VALUE `http://purl.org/dc/elements/1.1/`,
        dcterms      TYPE string VALUE `http://purl.org/dc/terms/`,
        xsi          TYPE string VALUE `http://www.w3.org/2001/XMLSchema-instance`,
      END OF cs_core.

    "! The relationship type of the style definitions (ECMA-376 Part 4, 9.2.12)
    CONSTANTS rel_styles TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`.

    "! Opens a document for reading.
    "! @parameter val    | the DOCX
    "! @parameter result | the reader
    "! @raising zabapdoc_cx_adoc_docx_error | the bytes are no package, or it has no main document
    CLASS-METHODS load
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_reader.

    "! The paragraphs of the body in their order, with the names of their styles.
    "! @parameter result | text and style of every paragraph
    "! @raising zabapdoc_cx_adoc_docx_error | the main document is no XML that can be read
    METHODS paragraphs
      RETURNING
        VALUE(result) TYPE ty_t_paragraph.

    "! The text of the body: the paragraphs of paragraphs( ), a line feed between two.
    "! @parameter result | the text
    "! @raising zabapdoc_cx_adoc_docx_error | the main document is no XML that can be read
    METHODS text
      RETURNING
        VALUE(result) TYPE string.

    "! The tables of the body in their order, as rows of cells of text.
    "! @parameter result | every table; a merged cell gives its text once and empty cells for the rest
    "! @raising zabapdoc_cx_adoc_docx_error | the main document is no XML that can be read
    METHODS tables
      RETURNING
        VALUE(result) TYPE ty_t_tables.

    "! The names a template uses, in the order they appear - each once per
    "! name, format, kind and table: {NAME} and {NAME:date} are two entries.
    "! @parameter result | name, format, kind and, inside a repeat, the table it belongs to
    "! @raising zabapdoc_cx_adoc_docx_error | a part is no XML that can be read
    METHODS placeholders
      RETURNING
        VALUE(result) TYPE ty_t_placeholder.

    "! The core properties: title, author, created and changed.
    "! @parameter result | the properties; initial where the document has none or a date cannot be read
    "! @raising zabapdoc_cx_adoc_docx_error | the part of the core properties is no XML that can be read
    METHODS properties
      RETURNING
        VALUE(result) TYPE ty_s_properties.

    "! The name of the part of the core properties of a package; empty when it has none.
    "! @parameter pkg    | the package
    "! @parameter result | the part: docProps/core.xml in what Word writes
    CLASS-METHODS core_part
      IMPORTING
        !pkg          TYPE REF TO zabapdoc_cl_adoc_docx_pkg
      RETURNING
        VALUE(result) TYPE string.

  PROTECTED SECTION.

  PRIVATE SECTION.

    TYPES:
      BEGIN OF ty_s_style,
        id   TYPE string,
        name TYPE string,
      END OF ty_s_style,
      ty_t_style TYPE STANDARD TABLE OF ty_s_style WITH EMPTY KEY.

    TYPES ty_t_index TYPE STANDARD TABLE OF i WITH EMPTY KEY.

    DATA mo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA mv_main TYPE string.
    "! the main document, its tags and the prefix of WordprocessingML
    DATA mv_xml TYPE string.
    DATA mt_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.
    DATA mv_w TYPE string.

    "! The node of the body; 0 when there is none
    METHODS body
      RETURNING
        VALUE(result) TYPE i.

    "! The element children of a node, a content control replaced by its content
    METHODS children
      IMPORTING
        !node         TYPE i
      RETURNING
        VALUE(result) TYPE ty_t_index.

    "! The first element child of a node with a local name; 0 when there is none
    METHODS child
      IMPORTING
        !node         TYPE i
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE i.

    "! The value of an attribute of a node, by its local name in WordprocessingML
    METHODS attr
      IMPORTING
        !node         TYPE i
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The text of a paragraph
    METHODS paragraph_text
      IMPORTING
        !node         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    "! The style of a paragraph: the name of its w:pStyle, else of the default paragraph style
    METHODS paragraph_style
      IMPORTING
        !node         TYPE i
        !styles       TYPE ty_t_style
      RETURNING
        VALUE(result) TYPE string.

    "! The paragraph styles of styles.xml; the default one with an empty id
    METHODS styles
      RETURNING
        VALUE(result) TYPE ty_t_style.

ENDCLASS.


CLASS zabapdoc_cl_adoc_docx_reader IMPLEMENTATION.

  METHOD load.

    result = NEW #( ).
    result->mo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( val ).
    LOOP AT result->mo_pkg->rels( ) INTO DATA(ls_rel)
         WHERE type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-office_document AND external = abap_false.
      result->mv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF result->mv_main IS INITIAL OR result->mo_pkg->has( result->mv_main ) = abap_false.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = COND #( WHEN zabapdoc_cl_adoc_docx_tpl=>is_strict( result->mo_pkg ) = abap_true
                        THEN `DOCX_READER - a Strict Open XML document: save it as a Word document (*.docx)`
                        ELSE `DOCX_READER - the package has no main document` ).
    ENDIF.
    result->mv_xml = result->mo_pkg->get_text( result->mv_main ).
    result->mt_node = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( result->mv_xml ).
    result->mv_w = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = result->mv_xml
                                                          namespace = zabapdoc_cl_adoc_docx_tpl=>ns_main
                                                          fallback  = `w:` ).

  ENDMETHOD.

  METHOD paragraphs.

    DATA(lt_style) = styles( ).
    LOOP AT children( body( ) ) INTO DATA(lv_node).
      IF mt_node[ lv_node ]-name = |{ mv_w }p|.
        INSERT VALUE #( text  = paragraph_text( lv_node )
                        style = paragraph_style( node   = lv_node
                                                 styles = lt_style ) ) INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD text.

    LOOP AT paragraphs( ) INTO DATA(ls_paragraph).
      IF sy-tabix > 1.
        result = result && |\n|.
      ENDIF.
      result = result && ls_paragraph-text.
    ENDLOOP.

  ENDMETHOD.

  METHOD tables.

    DATA lt_table TYPE ty_t_table.
    DATA lt_row   TYPE ty_t_row.
    DATA lv_text  TYPE string.

    LOOP AT children( body( ) ) INTO DATA(lv_table).
      IF mt_node[ lv_table ]-name <> |{ mv_w }tbl|.
        CONTINUE.
      ENDIF.
      CLEAR lt_table.
      LOOP AT children( lv_table ) INTO DATA(lv_row).
        IF mt_node[ lv_row ]-name <> |{ mv_w }tr|.
          CONTINUE.
        ENDIF.
        CLEAR lt_row.
        LOOP AT children( lv_row ) INTO DATA(lv_cell).
          IF mt_node[ lv_cell ]-name <> |{ mv_w }tc|.
            CONTINUE.
          ENDIF.
          CLEAR lv_text.
          DATA(lv_first) = abap_true.
          LOOP AT children( lv_cell ) INTO DATA(lv_paragraph).
            IF mt_node[ lv_paragraph ]-name <> |{ mv_w }p|.
              CONTINUE.
            ENDIF.
            IF lv_first = abap_false.
              lv_text = lv_text && |\n|.
            ENDIF.
            lv_first = abap_false.
            lv_text = lv_text && paragraph_text( lv_paragraph ).
          ENDLOOP.
          DATA(lv_properties) = child( node = lv_cell
                                       name = `tcPr` ).
          " the continuation of a merge down the rows: no text of its own
          DATA(lv_merge) = child( node = lv_properties
                                  name = `vMerge` ).
          IF lv_merge <> 0 AND attr( node = lv_merge
                                     name = `val` ) <> `restart`.
            CLEAR lv_text.
          ENDIF.
          INSERT lv_text INTO TABLE lt_row.
          " a merge across columns: an empty cell for every further column
          DATA(lv_span) = attr( node = child( node = lv_properties
                                              name = `gridSpan` )
                                name = `val` ).
          IF lv_span CO `0123456789` AND strlen( lv_span ) BETWEEN 1 AND 3.
            DO lv_span - 1 TIMES.
              INSERT `` INTO TABLE lt_row.
            ENDDO.
          ENDIF.
        ENDLOOP.
        INSERT lt_row INTO TABLE lt_table.
      ENDLOOP.
      INSERT lt_table INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD placeholders.

    TYPES:
      BEGIN OF ty_s_open,
        name TYPE string,
        kind TYPE string,
      END OF ty_s_open.

    DATA lt_open  TYPE STANDARD TABLE OF ty_s_open WITH EMPTY KEY.
    DATA lv_table TYPE string.
    DATA lv_kind  TYPE string.
    DATA lv_name  TYPE string.
    DATA lv_fmt   TYPE string.

    " the main document and the parts of its text, as fill( ) takes them
    DATA(lt_part) = VALUE string_table( ( mv_main ) ).
    LOOP AT mo_pkg->rels( mv_main ) INTO DATA(ls_rel)
         WHERE external = abap_false
           AND ( type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-header OR type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-footer
              OR type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-footnotes OR type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-endnotes ).
      IF mo_pkg->has( ls_rel-part ) = abap_true AND NOT line_exists( lt_part[ table_line = ls_rel-part ] ).
        INSERT ls_rel-part INTO TABLE lt_part.
      ENDIF.
    ENDLOOP.

    LOOP AT lt_part INTO DATA(lv_part).
      CLEAR lt_open.
      DATA(lv_xml) = zabapdoc_cl_adoc_docx_tpl=>join( mo_pkg->get_text( lv_part ) ).
      DATA(lv_w) = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = lv_xml
                                                          namespace = zabapdoc_cl_adoc_docx_tpl=>ns_main
                                                          fallback  = `w:` ).
      LOOP AT zabapdoc_cl_adoc_docx_pkg=>xml_nodes( lv_xml ) INTO DATA(ls_node)
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
        DATA(lt_found) = VALUE string_table( ).
        DATA(lv_image) = abap_false.
        IF ls_node-name = |{ lv_w }t| AND ls_node-match > 0.
          DATA(lv_from) = ls_node-offset + ls_node-length.
          DATA(lv_text) = substring( val = lv_xml
                                     off = lv_from
                                     len = find( val = lv_xml
                                                 sub = |</{ lv_w }t>|
                                                 off = lv_from ) - lv_from ).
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
            DATA(lv_candidate) = substring( val = lv_text
                                            off = lv_open
                                            len = lv_close - lv_open + 1 ).
            IF zabapdoc_cl_adoc_docx_tpl=>is_placeholder( lv_candidate ) = abap_true.
              INSERT lv_candidate INTO TABLE lt_found.
              lv_at = lv_close + 1.
            ELSE.
              lv_at = lv_open + 1.
            ENDIF.
          ENDDO.
        ELSEIF ls_node-name = `docPr` OR ls_node-name CP `*:docPr`.
          DATA(lv_descr) = condense( zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = lv_xml
                                                                                            off = ls_node-offset
                                                                                            len = ls_node-length )
                                                                          name = `descr` ) ).
          IF zabapdoc_cl_adoc_docx_tpl=>is_placeholder( lv_descr ) = abap_true AND lv_descr+1(1) NA `#?!/:`.
            INSERT lv_descr INTO TABLE lt_found.
            lv_image = abap_true.
          ENDIF.
        ENDIF.

        LOOP AT lt_found INTO DATA(lv_placeholder).
          DATA(lv_inner) = substring( val = lv_placeholder
                                      off = 1
                                      len = strlen( lv_placeholder ) - 2 ).
          DATA(lv_mark) = lv_inner(1).
          IF lv_mark CA `#?!/`.
            lv_inner = substring( val = lv_inner
                                  off = 1 ).
          ELSE.
            lv_mark = ``.
          ENDIF.
          SPLIT lv_inner AT `:` INTO lv_name lv_fmt.
          IF lv_fmt IS NOT INITIAL.
            lv_fmt = substring_after( val = lv_inner
                                      sub = `:` ).
          ENDIF.
          " the table of the innermost repeat open here
          CLEAR lv_table.
          DATA(lv_index) = lines( lt_open ).
          WHILE lv_index > 0.
            IF lt_open[ lv_index ]-kind = cs_placeholder-repeat.
              lv_table = lt_open[ lv_index ]-name.
              EXIT.
            ENDIF.
            lv_index = lv_index - 1.
          ENDWHILE.

          CASE lv_mark.
            WHEN `/`.
              " the end of the innermost open block of that name
              lv_index = lines( lt_open ).
              WHILE lv_index > 0.
                IF to_upper( lt_open[ lv_index ]-name ) = to_upper( lv_name ).
                  DELETE lt_open FROM lv_index TO lines( lt_open ).
                  EXIT.
                ENDIF.
                lv_index = lv_index - 1.
              ENDWHILE.
              CONTINUE.
            WHEN `#`.
              lv_kind = cs_placeholder-repeat.
            WHEN `?` OR `!`.
              lv_kind = cs_placeholder-condition.
            WHEN OTHERS.
              lv_kind = COND #( WHEN lv_image = abap_true THEN cs_placeholder-image ELSE cs_placeholder-value ).
          ENDCASE.
          DATA(ls_placeholder) = VALUE ty_s_placeholder( name   = lv_name
                                                         format = lv_fmt
                                                         kind   = lv_kind
                                                         table  = lv_table ).
          IF NOT line_exists( result[ name   = ls_placeholder-name
                                      format = ls_placeholder-format
                                      kind   = ls_placeholder-kind
                                      table  = ls_placeholder-table ] ).
            INSERT ls_placeholder INTO TABLE result.
          ENDIF.
          IF lv_mark = `#` OR lv_mark = `?` OR lv_mark = `!`.
            INSERT VALUE #( name = lv_name
                            kind = lv_kind ) INTO TABLE lt_open.
          ENDIF.
        ENDLOOP.
      ENDLOOP.
    ENDLOOP.

  ENDMETHOD.

  METHOD core_part.

    LOOP AT pkg->rels( ) INTO DATA(ls_rel) WHERE type = cs_core-relationship AND external = abap_false.
      IF pkg->has( ls_rel-part ) = abap_true.
        result = ls_rel-part.
        RETURN.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD properties.

    DATA lv_stamp TYPE timestampl.

    DATA(lv_part) = core_part( mo_pkg ).
    IF lv_part IS INITIAL.
      RETURN.
    ENDIF.
    DATA(lv_xml) = mo_pkg->get_text( lv_part ).
    DATA(lt_node) = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( lv_xml ).
    LOOP AT lt_node INTO DATA(ls_node) WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
      " the local name: the prefixes are those the part binds
      DATA(lv_local) = ls_node-name.
      IF lv_local CA `:`.
        lv_local = substring_after( val = lv_local
                                    sub = `:` ).
      ENDIF.
      DATA(lv_from) = ls_node-offset + ls_node-length.
      DATA(lv_text) = zabapdoc_cl_adoc_docx_context=>c_unescape_xml(
                          substring( val = lv_xml
                                     off = lv_from
                                     len = lt_node[ ls_node-match ]-offset - lv_from ) ).
      CASE lv_local.
        WHEN `title`.
          result-title = lv_text.
        WHEN `creator`.
          result-author = lv_text.
        WHEN `created` OR `modified`.
          TRY.
              lv_stamp = zabapdoc_cl_adoc_docx_context=>time_get_stampl_by_iso( condense( lv_text ) ).
            CATCH cx_root.
              CLEAR lv_stamp.
          ENDTRY.
          " without the fraction: assigned as it is, 59.9 seconds are rounded to
          " the second 60, which is no point in time
          IF lv_local = `created`.
            result-created = trunc( lv_stamp ).
          ELSE.
            result-changed = trunc( lv_stamp ).
          ENDIF.
      ENDCASE.
    ENDLOOP.

  ENDMETHOD.

  METHOD body.

    LOOP AT mt_node TRANSPORTING NO FIELDS WHERE name = |{ mv_w }body| AND kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      result = sy-tabix.
      RETURN.
    ENDLOOP.

  ENDMETHOD.

  METHOD children.

    IF node = 0 OR mt_node[ node ]-match = 0.
      RETURN.
    ENDIF.
    DATA(lv_end) = mt_node[ node ]-match.
    DATA(lv_index) = node + 1.
    WHILE lv_index < lv_end.
      DATA(ls_child) = mt_node[ lv_index ].
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
        IF ls_child-name = |{ mv_w }sdt|.
          " a content control: what stands in its content
          DATA(lv_content) = child( node = lv_index
                                    name = `sdtContent` ).
          INSERT LINES OF children( lv_content ) INTO TABLE result.
        ELSE.
          INSERT lv_index INTO TABLE result.
        ENDIF.
      ENDIF.
      lv_index = COND #( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                         THEN ls_child-match + 1
                         ELSE lv_index + 1 ).
    ENDWHILE.

  ENDMETHOD.

  METHOD child.

    IF node = 0 OR mt_node[ node ]-match = 0.
      RETURN.
    ENDIF.
    DATA(lv_end) = mt_node[ node ]-match.
    DATA(lv_index) = node + 1.
    WHILE lv_index < lv_end.
      DATA(ls_child) = mt_node[ lv_index ].
      IF ls_child-name = |{ mv_w }{ name }|
          AND ( ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty ).
        result = lv_index.
        RETURN.
      ENDIF.
      lv_index = COND #( WHEN ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0
                         THEN ls_child-match + 1
                         ELSE lv_index + 1 ).
    ENDWHILE.

  ENDMETHOD.

  METHOD attr.

    IF node = 0.
      RETURN.
    ENDIF.
    DATA(ls_node) = mt_node[ node ].
    result = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = mv_xml
                                                                    off = ls_node-offset
                                                                    len = ls_node-length )
                                                  name = |{ mv_w }{ name }| ).

  ENDMETHOD.

  METHOD paragraph_text.

    DATA(ls_p) = mt_node[ node ].
    IF ls_p-match = 0.
      RETURN.
    ENDIF.
    DATA(lv_index) = node + 1.
    WHILE lv_index < ls_p-match.
      DATA(ls_node) = mt_node[ lv_index ].
      DATA(lv_next) = lv_index + 1.
      IF ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
        IF ls_node-name = |{ mv_w }txbxContent| OR ls_node-name = |{ mv_w }p| OR ls_node-name = |{ mv_w }pPr|
            OR ls_node-name = |{ mv_w }del| OR ls_node-name = |{ mv_w }moveFrom|.
          " a text box or a paragraph in it: no text of this paragraph. Nor are its
          " properties: a tab stop (w:pPr/w:tabs/w:tab) has the name of a tab character.
          " Nor what a revision deleted - its text is w:delText, but its tabs and breaks
          " are those of any run - or moved away: that is w:t, and stands a second time
          " where it was moved to
          IF ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_node-match > 0.
            lv_next = ls_node-match + 1.
          ENDIF.
        ELSEIF ls_node-name = |{ mv_w }t| AND ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_node-match > 0.
          DATA(lv_from) = ls_node-offset + ls_node-length.
          result = result && zabapdoc_cl_adoc_docx_context=>c_unescape_xml(
                                 substring( val = mv_xml
                                            off = lv_from
                                            len = mt_node[ ls_node-match ]-offset - lv_from ) ).
          lv_next = ls_node-match + 1.
        ELSEIF ls_node-name = |{ mv_w }tab|.
          result = result && |\t|.
        ELSEIF ls_node-name = |{ mv_w }noBreakHyphen|.
          result = |{ result }-|.
        ELSEIF ls_node-name = |{ mv_w }br| OR ls_node-name = |{ mv_w }cr|.
          result = result && |\n|.
        ENDIF.
      ENDIF.
      lv_index = lv_next.
    ENDWHILE.

  ENDMETHOD.

  METHOD paragraph_style.

    DATA(lv_id) = attr( node = child( node = child( node = node
                                                    name = `pPr` )
                                      name = `pStyle` )
                        name = `val` ).
    LOOP AT styles INTO DATA(ls_style) WHERE id = lv_id.
      result = ls_style-name.
      RETURN.
    ENDLOOP.
    " a style styles.xml does not have: its id
    result = lv_id.

  ENDMETHOD.

  METHOD styles.

    DATA lv_part TYPE string.

    LOOP AT mo_pkg->rels( mv_main ) INTO DATA(ls_rel) WHERE type = rel_styles AND external = abap_false.
      lv_part = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF lv_part IS INITIAL OR mo_pkg->has( lv_part ) = abap_false.
      RETURN.
    ENDIF.

    DATA(lv_xml) = mo_pkg->get_text( lv_part ).
    DATA(lv_w) = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = lv_xml
                                                        namespace = zabapdoc_cl_adoc_docx_tpl=>ns_main
                                                        fallback  = `w:` ).
    DATA(lt_node) = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( lv_xml ).
    LOOP AT lt_node INTO DATA(ls_node) WHERE name = |{ lv_w }style| AND kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      DATA(lv_style) = sy-tabix.
      DATA(lv_tag) = substring( val = lv_xml
                                off = ls_node-offset
                                len = ls_node-length ).
      IF zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                              name = |{ lv_w }type| ) <> `paragraph`.
        CONTINUE.
      ENDIF.
      DATA(ls_style) = VALUE ty_s_style( id = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                                   name = |{ lv_w }styleId| ) ).
      LOOP AT lt_node INTO DATA(ls_name) FROM lv_style + 1 TO ls_node-match
           WHERE name = |{ lv_w }name| AND parent = lv_style.
        ls_style-name = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = lv_xml
                                                                               off = ls_name-offset
                                                                               len = ls_name-length )
                                                             name = |{ lv_w }val| ).
        EXIT.
      ENDLOOP.
      IF ls_style-name IS INITIAL.
        ls_style-name = ls_style-id.
      ENDIF.
      INSERT ls_style INTO TABLE result.
      " the default paragraph style is the style of a paragraph without w:pStyle
      DATA(lv_default) = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                              name = |{ lv_w }default| ).
      IF lv_default = `1` OR lv_default = `true` OR lv_default = `on`.
        INSERT VALUE #( id   = ``
                        name = ls_style-name ) INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
