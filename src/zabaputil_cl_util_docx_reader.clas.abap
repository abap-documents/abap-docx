"! <p class="shorttext synchronized">docx - read a document</p>
"! What is in a document: the text of its paragraphs with their styles.
"!
"! The paragraphs of the body are those that stand in the body itself, also
"! inside a content control (w:sdt) of the body - not those of tables
"! (see tables( )), of text boxes, headers or notes. The text of a
"! paragraph is the text of its runs, also of those in a hyperlink or a
"! field; a tab is a tab character, a break a line feed. Deleted text of a
"! revision is no text.
"!
"! tables( ) gives the tables of the body as rows of cells of text; the
"! text of a cell is that of its paragraphs, a line feed between two. A
"! cell merged across columns (w:gridSpan) gives its text once and an
"! empty cell for every further column; a cell that continues a merge
"! down the rows (w:vMerge) is empty. A table in a cell is no part of the
"! text of the cell.
CLASS zabaputil_cl_util_docx_reader DEFINITION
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

    "! The relationship type of the style definitions (ECMA-376 Part 4, 9.2.12)
    CONSTANTS rel_styles TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`.

    "! Opens a document for reading.
    "! @parameter val    | the DOCX
    "! @parameter result | the reader
    "! @raising zabaputil_cx_util_docx_error | the bytes are no package, or it has no main document
    CLASS-METHODS load
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_reader
      RAISING
        zabaputil_cx_util_docx_error.

    "! The paragraphs of the body in their order, with the names of their styles.
    "! @parameter result | text and style of every paragraph
    "! @raising zabaputil_cx_util_docx_error | the main document is no XML that can be read
    METHODS paragraphs
      RETURNING
        VALUE(result) TYPE ty_t_paragraph
      RAISING
        zabaputil_cx_util_docx_error.

    "! The text of the body: the paragraphs of paragraphs( ), a line feed between two.
    "! @parameter result | the text
    "! @raising zabaputil_cx_util_docx_error | the main document is no XML that can be read
    METHODS text
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

    "! The tables of the body in their order, as rows of cells of text.
    "! @parameter result | every table; a merged cell gives its text once and empty cells for the rest
    "! @raising zabaputil_cx_util_docx_error | the main document is no XML that can be read
    METHODS tables
      RETURNING
        VALUE(result) TYPE ty_t_tables
      RAISING
        zabaputil_cx_util_docx_error.

  PROTECTED SECTION.

  PRIVATE SECTION.

    TYPES:
      BEGIN OF ty_s_style,
        id   TYPE string,
        name TYPE string,
      END OF ty_s_style,
      ty_t_style TYPE STANDARD TABLE OF ty_s_style WITH EMPTY KEY.

    TYPES ty_t_index TYPE STANDARD TABLE OF i WITH EMPTY KEY.

    DATA mo_pkg TYPE REF TO zabaputil_cl_util_docx_pkg.
    DATA mv_main TYPE string.
    "! the main document, its tags and the prefix of WordprocessingML
    DATA mv_xml TYPE string.
    DATA mt_node TYPE zabaputil_cl_util_docx_pkg=>ty_t_node.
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
        VALUE(result) TYPE ty_t_style
      RAISING
        zabaputil_cx_util_docx_error.

ENDCLASS.


CLASS zabaputil_cl_util_docx_reader IMPLEMENTATION.

  METHOD load.

    result = NEW #( ).
    result->mo_pkg = zabaputil_cl_util_docx_pkg=>load( val ).
    LOOP AT result->mo_pkg->rels( ) INTO DATA(ls_rel)
         WHERE type = zabaputil_cl_util_docx_tpl=>cs_rel-office_document AND external = abap_false.
      result->mv_main = ls_rel-part.
      EXIT.
    ENDLOOP.
    IF result->mv_main IS INITIAL OR result->mo_pkg->has( result->mv_main ) = abap_false.
      RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
        EXPORTING
          val = `DOCX_READER - the package has no main document`.
    ENDIF.
    result->mv_xml = result->mo_pkg->get_text( result->mv_main ).
    result->mt_node = zabaputil_cl_util_docx_pkg=>xml_nodes( result->mv_xml ).
    result->mv_w = zabaputil_cl_util_docx_pkg=>xml_prefix( xml       = result->mv_xml
                                                           namespace = zabaputil_cl_util_docx_tpl=>ns_main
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

    LOOP AT children( body( ) ) INTO DATA(lv_table) WHERE table_line > 0.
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

  METHOD body.

    LOOP AT mt_node INTO DATA(ls_node) WHERE name = |{ mv_w }body| AND kind = zabaputil_cl_util_docx_pkg=>cs_kind-open.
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
      IF ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open OR ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty.
        IF ls_child-name = |{ mv_w }sdt|.
          " a content control: what stands in its content
          DATA(lv_content) = child( node = lv_index
                                    name = `sdtContent` ).
          INSERT LINES OF children( lv_content ) INTO TABLE result.
        ELSE.
          INSERT lv_index INTO TABLE result.
        ENDIF.
      ENDIF.
      lv_index = COND #( WHEN ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND ls_child-match > 0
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
         AND ( ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open OR ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty ).
        result = lv_index.
        RETURN.
      ENDIF.
      lv_index = COND #( WHEN ls_child-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND ls_child-match > 0
                         THEN ls_child-match + 1
                         ELSE lv_index + 1 ).
    ENDWHILE.

  ENDMETHOD.

  METHOD attr.

    IF node = 0.
      RETURN.
    ENDIF.
    DATA(ls_node) = mt_node[ node ].
    result = zabaputil_cl_util_docx_pkg=>xml_attr( tag  = substring( val = mv_xml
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
      IF ls_node-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open OR ls_node-kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty.
        IF ls_node-name = |{ mv_w }txbxContent| OR ls_node-name = |{ mv_w }p|.
          " a text box or a paragraph in it: no text of this paragraph
          IF ls_node-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND ls_node-match > 0.
            lv_next = ls_node-match + 1.
          ENDIF.
        ELSEIF ls_node-name = |{ mv_w }t| AND ls_node-kind = zabaputil_cl_util_docx_pkg=>cs_kind-open AND ls_node-match > 0.
          DATA(lv_from) = ls_node-offset + ls_node-length.
          result = result && zabaputil_cl_util_docx_context=>c_unescape_xml(
                                 substring( val = mv_xml
                                            off = lv_from
                                            len = mt_node[ ls_node-match ]-offset - lv_from ) ).
          lv_next = ls_node-match + 1.
        ELSEIF ls_node-name = |{ mv_w }tab|.
          result = result && |\t|.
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
    DATA(lv_w) = zabaputil_cl_util_docx_pkg=>xml_prefix( xml       = lv_xml
                                                         namespace = zabaputil_cl_util_docx_tpl=>ns_main
                                                         fallback  = `w:` ).
    DATA(lt_node) = zabaputil_cl_util_docx_pkg=>xml_nodes( lv_xml ).
    LOOP AT lt_node INTO DATA(ls_node) WHERE name = |{ lv_w }style| AND kind = zabaputil_cl_util_docx_pkg=>cs_kind-open.
      DATA(lv_style) = sy-tabix.
      DATA(lv_tag) = substring( val = lv_xml
                                off = ls_node-offset
                                len = ls_node-length ).
      IF zabaputil_cl_util_docx_pkg=>xml_attr( tag  = lv_tag
                                               name = |{ lv_w }type| ) <> `paragraph`.
        CONTINUE.
      ENDIF.
      DATA(ls_style) = VALUE ty_s_style( id = zabaputil_cl_util_docx_pkg=>xml_attr( tag  = lv_tag
                                                                                   name = |{ lv_w }styleId| ) ).
      LOOP AT lt_node INTO DATA(ls_name) FROM lv_style + 1 TO ls_node-match
           WHERE name = |{ lv_w }name| AND parent = lv_style.
        ls_style-name = zabaputil_cl_util_docx_pkg=>xml_attr( tag  = substring( val = lv_xml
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
      DATA(lv_default) = zabaputil_cl_util_docx_pkg=>xml_attr( tag  = lv_tag
                                                               name = |{ lv_w }default| ).
      IF lv_default = `1` OR lv_default = `true` OR lv_default = `on`.
        INSERT VALUE #( id   = ``
                        name = ls_style-name ) INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
