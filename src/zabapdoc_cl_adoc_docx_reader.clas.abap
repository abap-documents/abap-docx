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
      ty_t_paragraph TYPE STANDARD TABLE OF ty_s_paragraph WITH DEFAULT KEY.

    "! A row of a table: its cells
    TYPES ty_t_row TYPE string_table.
    "! A table: its rows
    TYPES ty_t_table TYPE STANDARD TABLE OF ty_t_row WITH DEFAULT KEY.
    "! The tables of a document
    TYPES ty_t_tables TYPE STANDARD TABLE OF ty_t_table WITH DEFAULT KEY.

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
      ty_t_placeholder TYPE STANDARD TABLE OF ty_s_placeholder WITH DEFAULT KEY.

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
      ty_t_style TYPE STANDARD TABLE OF ty_s_style WITH DEFAULT KEY.

    TYPES ty_t_index TYPE STANDARD TABLE OF i WITH DEFAULT KEY.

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
    DATA temp44 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF temp44.
      DATA temp45 TYPE string.

    CREATE OBJECT result.
    result->mo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( val ).
    temp44 = result->mo_pkg->rels( ).
    LOOP AT temp44 INTO ls_rel
         WHERE type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-office_document AND external = abap_false.
      result->mv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF result->mv_main IS INITIAL OR result->mo_pkg->has( result->mv_main ) = abap_false.
      IF zabapdoc_cl_adoc_docx_tpl=>is_strict( result->mo_pkg ) = abap_true.
        temp45 = `DOCX_READER - a Strict Open XML document: save it as a Word document (*.docx)`.
      ELSE.
        temp45 = `DOCX_READER - the package has no main document`.
      ENDIF.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = temp45.
    ENDIF.
    result->mv_xml = result->mo_pkg->get_text( result->mv_main ).
    result->mt_node = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( result->mv_xml ).
    result->mv_w = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = result->mv_xml
                                                          namespace = zabapdoc_cl_adoc_docx_tpl=>ns_main
                                                          fallback  = `w:` ).

  ENDMETHOD.

  METHOD paragraphs.

    DATA lt_style TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_style.
    DATA temp46 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_index.
    DATA lv_node LIKE LINE OF temp46.
      FIELD-SYMBOLS <temp47> LIKE LINE OF mt_node.
      DATA temp48 LIKE sy-tabix.
        DATA temp49 TYPE zabapdoc_cl_adoc_docx_reader=>ty_s_paragraph.
    lt_style = styles( ).
    temp46 = children( body( ) ).
    LOOP AT temp46 INTO lv_node.
      temp48 = sy-tabix.
      READ TABLE mt_node INDEX lv_node ASSIGNING <temp47>.
      sy-tabix = temp48.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      IF <temp47>-name = |{ mv_w }p|.
        CLEAR temp49.
        temp49-text = paragraph_text( lv_node ).
        temp49-style = paragraph_style( node = lv_node styles = lt_style ).
        INSERT temp49 INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD text.

    DATA temp50 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph.
    DATA ls_paragraph LIKE LINE OF temp50.
    temp50 = paragraphs( ).
    LOOP AT temp50 INTO ls_paragraph.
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

    DATA temp51 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_index.
    DATA lv_table LIKE LINE OF temp51.
      FIELD-SYMBOLS <temp52> LIKE LINE OF mt_node.
      DATA temp53 LIKE sy-tabix.
      DATA temp54 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_index.
      DATA lv_row LIKE LINE OF temp54.
        FIELD-SYMBOLS <temp55> LIKE LINE OF mt_node.
        DATA temp56 LIKE sy-tabix.
        DATA temp57 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_index.
        DATA lv_cell LIKE LINE OF temp57.
          FIELD-SYMBOLS <temp58> LIKE LINE OF mt_node.
          DATA temp59 LIKE sy-tabix.
          DATA lv_first LIKE abap_true.
          DATA temp60 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_index.
          DATA lv_paragraph LIKE LINE OF temp60.
            FIELD-SYMBOLS <temp61> LIKE LINE OF mt_node.
            DATA temp62 LIKE sy-tabix.
          DATA lv_properties TYPE i.
          DATA lv_merge TYPE i.
          DATA lv_span TYPE string.
    temp51 = children( body( ) ).
    LOOP AT temp51 INTO lv_table.
      temp53 = sy-tabix.
      READ TABLE mt_node INDEX lv_table ASSIGNING <temp52>.
      sy-tabix = temp53.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      IF <temp52>-name <> |{ mv_w }tbl|.
        CONTINUE.
      ENDIF.
      CLEAR lt_table.
      temp54 = children( lv_table ).
      LOOP AT temp54 INTO lv_row.
        temp56 = sy-tabix.
        READ TABLE mt_node INDEX lv_row ASSIGNING <temp55>.
        sy-tabix = temp56.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        IF <temp55>-name <> |{ mv_w }tr|.
          CONTINUE.
        ENDIF.
        CLEAR lt_row.
        temp57 = children( lv_row ).
        LOOP AT temp57 INTO lv_cell.
          temp59 = sy-tabix.
          READ TABLE mt_node INDEX lv_cell ASSIGNING <temp58>.
          sy-tabix = temp59.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          IF <temp58>-name <> |{ mv_w }tc|.
            CONTINUE.
          ENDIF.
          CLEAR lv_text.
          lv_first = abap_true.
          temp60 = children( lv_cell ).
          LOOP AT temp60 INTO lv_paragraph.
            temp62 = sy-tabix.
            READ TABLE mt_node INDEX lv_paragraph ASSIGNING <temp61>.
            sy-tabix = temp62.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            IF <temp61>-name <> |{ mv_w }p|.
              CONTINUE.
            ENDIF.
            IF lv_first = abap_false.
              lv_text = lv_text && |\n|.
            ENDIF.
            lv_first = abap_false.
            lv_text = lv_text && paragraph_text( lv_paragraph ).
          ENDLOOP.
          lv_properties = child( node = lv_cell
                                       name = `tcPr` ).
          " the continuation of a merge down the rows: no text of its own
          lv_merge = child( node = lv_properties
                                  name = `vMerge` ).
          IF lv_merge <> 0 AND attr( node = lv_merge
                                     name = `val` ) <> `restart`.
            CLEAR lv_text.
          ENDIF.
          INSERT lv_text INTO TABLE lt_row.
          " a merge across columns: an empty cell for every further column
          lv_span = attr( node = child( node = lv_properties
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

    DATA lt_open  TYPE STANDARD TABLE OF ty_s_open WITH DEFAULT KEY.
    DATA lv_table TYPE string.
    DATA lv_kind  TYPE string.
    DATA lv_name  TYPE string.
    DATA lv_fmt   TYPE string.

    " the main document and the parts of its text, as fill( ) takes them
    DATA temp63 TYPE string_table.
    DATA lt_part LIKE temp63.
    DATA temp65 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF temp65.
      DATA temp66 LIKE sy-subrc.
    DATA lv_part LIKE LINE OF lt_part.
      DATA lv_xml TYPE string.
      DATA lv_w TYPE string.
      DATA temp67 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.
      DATA ls_node LIKE LINE OF temp67.
        DATA temp68 TYPE string_table.
        DATA lt_found LIKE temp68.
        DATA lv_image LIKE abap_false.
          DATA lv_from TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-offset.
          DATA lv_text TYPE string.
          DATA lv_at TYPE i.
            DATA lv_open TYPE i.
            DATA lv_close TYPE i.
            DATA lv_candidate TYPE string.
          DATA lv_descr TYPE string.
        DATA lv_placeholder LIKE LINE OF lt_found.
          DATA lv_inner TYPE string.
          DATA lv_mark TYPE string.
          DATA lv_index TYPE i.
            FIELD-SYMBOLS <temp69> LIKE LINE OF lt_open.
            DATA temp70 LIKE sy-tabix.
              FIELD-SYMBOLS <temp71> LIKE LINE OF lt_open.
              DATA temp72 LIKE sy-tabix.
                FIELD-SYMBOLS <temp73> LIKE LINE OF lt_open.
                DATA temp74 LIKE sy-tabix.
              DATA temp75 TYPE string.
          DATA temp76 TYPE ty_s_placeholder.
          DATA ls_placeholder LIKE temp76.
          DATA temp77 LIKE sy-subrc.
            DATA temp78 TYPE ty_s_open.
    CLEAR temp63.
    INSERT mv_main INTO TABLE temp63.
    lt_part = temp63.
    temp65 = mo_pkg->rels( mv_main ).
    LOOP AT temp65 INTO ls_rel
         WHERE external = abap_false
           AND ( type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-header OR type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-footer
              OR type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-footnotes OR type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-endnotes ).
      READ TABLE lt_part WITH KEY table_line = ls_rel-part TRANSPORTING NO FIELDS.
      temp66 = sy-subrc.
      IF mo_pkg->has( ls_rel-part ) = abap_true AND NOT temp66 = 0.
        INSERT ls_rel-part INTO TABLE lt_part.
      ENDIF.
    ENDLOOP.

    LOOP AT lt_part INTO lv_part.
      CLEAR lt_open.
      lv_xml = zabapdoc_cl_adoc_docx_tpl=>join( mo_pkg->get_text( lv_part ) ).
      lv_w = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = lv_xml
                                                          namespace = zabapdoc_cl_adoc_docx_tpl=>ns_main
                                                          fallback  = `w:` ).
      temp67 = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( lv_xml ).
      LOOP AT temp67 INTO ls_node
           WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
        CLEAR temp68.
        lt_found = temp68.
        lv_image = abap_false.
        IF ls_node-name = |{ lv_w }t| AND ls_node-match > 0.
          lv_from = ls_node-offset + ls_node-length.
          lv_text = substring( val = lv_xml
                                     off = lv_from
                                     len = find( val = lv_xml
                                                 sub = |</{ lv_w }t>|
                                                 off = lv_from ) - lv_from ).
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
            lv_candidate = substring( val = lv_text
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
          lv_descr = condense( zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = lv_xml
                                                                                            off = ls_node-offset
                                                                                            len = ls_node-length )
                                                                          name = `descr` ) ).
          IF zabapdoc_cl_adoc_docx_tpl=>is_placeholder( lv_descr ) = abap_true AND lv_descr+1(1) NA `#?!/:`.
            INSERT lv_descr INTO TABLE lt_found.
            lv_image = abap_true.
          ENDIF.
        ENDIF.

        LOOP AT lt_found INTO lv_placeholder.
          lv_inner = substring( val = lv_placeholder
                                      off = 1
                                      len = strlen( lv_placeholder ) - 2 ).
          lv_mark = lv_inner(1).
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
          lv_index = lines( lt_open ).
          WHILE lv_index > 0.
            temp70 = sy-tabix.
            READ TABLE lt_open INDEX lv_index ASSIGNING <temp69>.
            sy-tabix = temp70.
            IF sy-subrc <> 0.
              ASSERT 1 = 0.
            ENDIF.
            IF <temp69>-kind = cs_placeholder-repeat.
              temp72 = sy-tabix.
              READ TABLE lt_open INDEX lv_index ASSIGNING <temp71>.
              sy-tabix = temp72.
              IF sy-subrc <> 0.
                ASSERT 1 = 0.
              ENDIF.
              lv_table = <temp71>-name.
              EXIT.
            ENDIF.
            lv_index = lv_index - 1.
          ENDWHILE.

          CASE lv_mark.
            WHEN `/`.
              " the end of the innermost open block of that name
              lv_index = lines( lt_open ).
              WHILE lv_index > 0.
                temp74 = sy-tabix.
                READ TABLE lt_open INDEX lv_index ASSIGNING <temp73>.
                sy-tabix = temp74.
                IF sy-subrc <> 0.
                  ASSERT 1 = 0.
                ENDIF.
                IF to_upper( <temp73>-name ) = to_upper( lv_name ).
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
              IF lv_image = abap_true.
                temp75 = cs_placeholder-image.
              ELSE.
                temp75 = cs_placeholder-value.
              ENDIF.
              lv_kind = temp75.
          ENDCASE.
          CLEAR temp76.
          temp76-name = lv_name.
          temp76-format = lv_fmt.
          temp76-kind = lv_kind.
          temp76-table = lv_table.
          ls_placeholder = temp76.
          READ TABLE result WITH KEY name = ls_placeholder-name format = ls_placeholder-format kind = ls_placeholder-kind table = ls_placeholder-table TRANSPORTING NO FIELDS.
          temp77 = sy-subrc.
          IF NOT temp77 = 0.
            INSERT ls_placeholder INTO TABLE result.
          ENDIF.
          IF lv_mark = `#` OR lv_mark = `?` OR lv_mark = `!`.
            CLEAR temp78.
            temp78-name = lv_name.
            temp78-kind = lv_kind.
            INSERT temp78 INTO TABLE lt_open.
          ENDIF.
        ENDLOOP.
      ENDLOOP.
    ENDLOOP.

  ENDMETHOD.

  METHOD core_part.

    DATA temp79 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF temp79.
    temp79 = pkg->rels( ).
    LOOP AT temp79 INTO ls_rel WHERE type = cs_core-relationship AND external = abap_false.
      IF pkg->has( ls_rel-part ) = abap_true.
        result = ls_rel-part.
        RETURN.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD properties.

    DATA lv_stamp TYPE timestampl.

    DATA lv_part TYPE string.
    DATA lv_xml TYPE string.
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.
    DATA ls_node LIKE LINE OF lt_node.
      DATA lv_local LIKE ls_node-name.
      DATA lv_from TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-offset.
      DATA lv_text TYPE string.
      FIELD-SYMBOLS <temp16> LIKE LINE OF lt_node.
      DATA temp17 LIKE sy-tabix.
    lv_part = core_part( mo_pkg ).
    IF lv_part IS INITIAL.
      RETURN.
    ENDIF.
    lv_xml = mo_pkg->get_text( lv_part ).
    lt_node = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( lv_xml ).
    LOOP AT lt_node INTO ls_node WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND match > 0.
      " the local name: the prefixes are those the part binds
      lv_local = ls_node-name.
      IF lv_local CA `:`.
        lv_local = substring_after( val = lv_local
                                    sub = `:` ).
      ENDIF.
      lv_from = ls_node-offset + ls_node-length.
      temp17 = sy-tabix.
      READ TABLE lt_node INDEX ls_node-match ASSIGNING <temp16>.
      sy-tabix = temp17.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      lv_text = zabapdoc_cl_adoc_docx_context=>c_unescape_xml(
                          substring( val = lv_xml
                                     off = lv_from
                                     len = <temp16>-offset - lv_from ) ).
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

    FIELD-SYMBOLS <temp80> LIKE LINE OF mt_node.
    DATA temp81 LIKE sy-tabix.
    DATA lv_end TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-match.
    FIELD-SYMBOLS <temp18> LIKE LINE OF mt_node.
    DATA temp19 LIKE sy-tabix.
    DATA lv_index TYPE i.
      DATA ls_child LIKE LINE OF mt_node.
      FIELD-SYMBOLS <temp20> LIKE LINE OF mt_node.
      DATA temp21 LIKE sy-tabix.
          DATA lv_content TYPE i.
      DATA temp82 TYPE i.
    IF NOT ( node = 0 ).
      temp81 = sy-tabix.
      READ TABLE mt_node INDEX node ASSIGNING <temp80>.
      sy-tabix = temp81.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
    ENDIF.
    IF node = 0 OR <temp80>-match = 0.
      RETURN.
    ENDIF.
    temp19 = sy-tabix.
    READ TABLE mt_node INDEX node ASSIGNING <temp18>.
    sy-tabix = temp19.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    lv_end = <temp18>-match.
    lv_index = node + 1.
    WHILE lv_index < lv_end.
      temp21 = sy-tabix.
      READ TABLE mt_node INDEX lv_index ASSIGNING <temp20>.
      sy-tabix = temp21.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_child = <temp20>.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
        IF ls_child-name = |{ mv_w }sdt|.
          " a content control: what stands in its content
          lv_content = child( node = lv_index
                                    name = `sdtContent` ).
          INSERT LINES OF children( lv_content ) INTO TABLE result.
        ELSE.
          INSERT lv_index INTO TABLE result.
        ENDIF.
      ENDIF.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
        temp82 = ls_child-match + 1.
      ELSE.
        temp82 = lv_index + 1.
      ENDIF.
      lv_index = temp82.
    ENDWHILE.

  ENDMETHOD.

  METHOD child.

    FIELD-SYMBOLS <temp83> LIKE LINE OF mt_node.
    DATA temp84 LIKE sy-tabix.
    DATA lv_end TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-match.
    FIELD-SYMBOLS <temp22> LIKE LINE OF mt_node.
    DATA temp23 LIKE sy-tabix.
    DATA lv_index TYPE i.
      DATA ls_child LIKE LINE OF mt_node.
      FIELD-SYMBOLS <temp24> LIKE LINE OF mt_node.
      DATA temp25 LIKE sy-tabix.
      DATA temp85 TYPE i.
    IF NOT ( node = 0 ).
      temp84 = sy-tabix.
      READ TABLE mt_node INDEX node ASSIGNING <temp83>.
      sy-tabix = temp84.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
    ENDIF.
    IF node = 0 OR <temp83>-match = 0.
      RETURN.
    ENDIF.
    temp23 = sy-tabix.
    READ TABLE mt_node INDEX node ASSIGNING <temp22>.
    sy-tabix = temp23.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    lv_end = <temp22>-match.
    lv_index = node + 1.
    WHILE lv_index < lv_end.
      temp25 = sy-tabix.
      READ TABLE mt_node INDEX lv_index ASSIGNING <temp24>.
      sy-tabix = temp25.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_child = <temp24>.
      IF ls_child-name = |{ mv_w }{ name }|
          AND ( ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty ).
        result = lv_index.
        RETURN.
      ENDIF.
      IF ls_child-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open AND ls_child-match > 0.
        temp85 = ls_child-match + 1.
      ELSE.
        temp85 = lv_index + 1.
      ENDIF.
      lv_index = temp85.
    ENDWHILE.

  ENDMETHOD.

  METHOD attr.
    DATA ls_node LIKE LINE OF mt_node.
    FIELD-SYMBOLS <temp26> LIKE LINE OF mt_node.
    DATA temp27 LIKE sy-tabix.

    IF node = 0.
      RETURN.
    ENDIF.
    temp27 = sy-tabix.
    READ TABLE mt_node INDEX node ASSIGNING <temp26>.
    sy-tabix = temp27.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_node = <temp26>.
    result = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = substring( val = mv_xml
                                                                    off = ls_node-offset
                                                                    len = ls_node-length )
                                                  name = |{ mv_w }{ name }| ).

  ENDMETHOD.

  METHOD paragraph_text.

    DATA ls_p LIKE LINE OF mt_node.
    FIELD-SYMBOLS <temp28> LIKE LINE OF mt_node.
    DATA temp29 LIKE sy-tabix.
    DATA lv_index TYPE i.
      DATA ls_node LIKE LINE OF mt_node.
      FIELD-SYMBOLS <temp30> LIKE LINE OF mt_node.
      DATA temp31 LIKE sy-tabix.
      DATA lv_next TYPE i.
          DATA lv_from TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_node-offset.
          FIELD-SYMBOLS <temp86> LIKE LINE OF mt_node.
          DATA temp87 LIKE sy-tabix.
    temp29 = sy-tabix.
    READ TABLE mt_node INDEX node ASSIGNING <temp28>.
    sy-tabix = temp29.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_p = <temp28>.
    IF ls_p-match = 0.
      RETURN.
    ENDIF.
    lv_index = node + 1.
    WHILE lv_index < ls_p-match.
      temp31 = sy-tabix.
      READ TABLE mt_node INDEX lv_index ASSIGNING <temp30>.
      sy-tabix = temp31.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      ls_node = <temp30>.
      lv_next = lv_index + 1.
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
          lv_from = ls_node-offset + ls_node-length.
          temp87 = sy-tabix.
          READ TABLE mt_node INDEX ls_node-match ASSIGNING <temp86>.
          sy-tabix = temp87.
          IF sy-subrc <> 0.
            ASSERT 1 = 0.
          ENDIF.
          result = result && zabapdoc_cl_adoc_docx_context=>c_unescape_xml(
                                 substring( val = mv_xml
                                            off = lv_from
                                            len = <temp86>-offset - lv_from ) ).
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

    DATA lv_id TYPE string.
    DATA ls_style LIKE LINE OF styles.
    lv_id = attr( node = child( node = child( node = node
                                                    name = `pPr` )
                                      name = `pStyle` )
                        name = `val` ).
    LOOP AT styles INTO ls_style WHERE id = lv_id.
      result = ls_style-name.
      RETURN.
    ENDLOOP.
    " a style styles.xml does not have: its id
    result = lv_id.

  ENDMETHOD.

  METHOD styles.

    DATA lv_part TYPE string.

    DATA temp88 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF temp88.
    DATA lv_xml TYPE string.
    DATA lv_w TYPE string.
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.
    DATA ls_node LIKE LINE OF lt_node.
      DATA lv_style LIKE sy-tabix.
      DATA lv_tag TYPE string.
      DATA temp89 TYPE ty_s_style.
      DATA ls_style LIKE temp89.
      DATA ls_name LIKE LINE OF lt_node.
      DATA lv_default TYPE string.
        DATA temp90 TYPE zabapdoc_cl_adoc_docx_reader=>ty_s_style.
    temp88 = mo_pkg->rels( mv_main ).
    LOOP AT temp88 INTO ls_rel WHERE type = rel_styles AND external = abap_false.
      lv_part = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF lv_part IS INITIAL OR mo_pkg->has( lv_part ) = abap_false.
      RETURN.
    ENDIF.

    lv_xml = mo_pkg->get_text( lv_part ).
    lv_w = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = lv_xml
                                                        namespace = zabapdoc_cl_adoc_docx_tpl=>ns_main
                                                        fallback  = `w:` ).
    lt_node = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( lv_xml ).
    LOOP AT lt_node INTO ls_node WHERE name = |{ lv_w }style| AND kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open.
      lv_style = sy-tabix.
      lv_tag = substring( val = lv_xml
                                off = ls_node-offset
                                len = ls_node-length ).
      IF zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                              name = |{ lv_w }type| ) <> `paragraph`.
        CONTINUE.
      ENDIF.
      CLEAR temp89.
      temp89-id = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag = lv_tag name = |{ lv_w }styleId| ).
      ls_style = temp89.
      LOOP AT lt_node INTO ls_name FROM lv_style + 1 TO ls_node-match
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
      lv_default = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                              name = |{ lv_w }default| ).
      IF lv_default = `1` OR lv_default = `true` OR lv_default = `on`.
        CLEAR temp90.
        temp90-id = ``.
        temp90-name = ls_style-name.
        INSERT temp90 INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
