"! The documents the tests of this class write, for the reference tools of
"! the workflow docx_validate (.github/scripts/docx-validate.mjs)
CLASS ltcl_output DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    TYPES:
      BEGIN OF ty_s_document,
        name     TYPE string,
        docx     TYPE xstring,
        text     TYPE string_table,
        original TYPE xstring,
      END OF ty_s_document,
      ty_t_document TYPE STANDARD TABLE OF ty_s_document WITH EMPTY KEY.

    CLASS-METHODS documents
      RETURNING
        VALUE(result) TYPE ty_t_document.

  PRIVATE SECTION.

    METHODS every_document_reads FOR TESTING.

ENDCLASS.


CLASS ltcl_render DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    METHODS parts FOR TESTING.
    METHODS page_a4 FOR TESTING.
    METHODS styles FOR TESTING.
    METHODS empty_body FOR TESTING.

ENDCLASS.


CLASS ltcl_render IMPLEMENTATION.

  METHOD parts.

    DATA(lo_pkg) = zabaputil_cl_util_docx_pkg=>load( zabaputil_cl_util_docx=>create( )->render( ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabaputil_cl_util_docx_pkg=>ty_t_part(
                  ( name = `_rels/.rels`                  content_type = zabaputil_cl_util_docx_pkg=>ct_relationships )
                  ( name = `word/document.xml`            content_type = zabaputil_cl_util_docx_doc=>cs_part-ct_main )
                  ( name = `word/_rels/document.xml.rels` content_type = zabaputil_cl_util_docx_pkg=>ct_relationships )
                  ( name = `word/styles.xml`              content_type = zabaputil_cl_util_docx_doc=>cs_part-ct_styles ) )
        act = lo_pkg->parts( ) ).
    DATA(lt_rel) = lo_pkg->rels( `word/document.xml` ).
    cl_abap_unit_assert=>assert_equals( exp = `word/styles.xml`
                                        act = lt_rel[ type = zabaputil_cl_util_docx_doc=>cs_part-rel_styles ]-part ).

  ENDMETHOD.

  METHOD page_a4.

    cl_abap_unit_assert=>assert_char_cp(
        act = zabaputil_cl_util_docx_pkg=>load( zabaputil_cl_util_docx=>create( )->render( ) )->get_text( `word/document.xml` )
        exp = `*<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>*</w:sectPr></w:body>*` ).

  ENDMETHOD.

  METHOD styles.

    DATA(lv_xml) = zabaputil_cl_util_docx_pkg=>load( zabaputil_cl_util_docx=>create( )->render( ) )->get_text( `word/styles.xml` ).

    LOOP AT VALUE string_table( ( `w:styleId="Normal"><w:name w:val="Normal"/>` )
                                ( `w:styleId="Title"><w:name w:val="Title"/>` )
                                ( `w:styleId="Heading1"><w:name w:val="heading 1"/>` )
                                ( `w:styleId="Heading2"><w:name w:val="heading 2"/>` )
                                ( `w:styleId="Heading3"><w:name w:val="heading 3"/>` )
                                ( `w:styleId="TableGrid"><w:name w:val="Table Grid"/>` )
                                ( `<w:rFonts w:ascii="Arial"` ) ) INTO DATA(lv_style).
      cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                           exp = |*{ lv_style }*| ).
    ENDLOOP.

  ENDMETHOD.

  METHOD empty_body.

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabaputil_cl_util_docx_reader=>ty_t_paragraph( ( text = `` style = `Normal` ) )
        act = zabaputil_cl_util_docx=>read( zabaputil_cl_util_docx=>create( )->render( ) )->paragraphs( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    INSERT VALUE #( name = `doc-empty`
                    docx = zabaputil_cl_util_docx=>create( )->render( )
                    text = VALUE #( ( `` ) ) ) INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_reads.

    LOOP AT documents( ) INTO DATA(ls_document).
      cl_abap_unit_assert=>assert_not_initial( act = zabaputil_cl_util_docx=>read( ls_document-docx )->paragraphs( )
                                               msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
