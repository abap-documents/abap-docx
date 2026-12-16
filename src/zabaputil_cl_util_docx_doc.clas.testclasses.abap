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


CLASS ltcl_text DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! The body of a rendered document, between w:body and w:sectPr
    CLASS-METHODS body
      IMPORTING
        !doc          TYPE REF TO zabaputil_cl_util_docx_doc
      RETURNING
        VALUE(result) TYPE string.

  PRIVATE SECTION.

    METHODS paragraph FOR TESTING.
    METHODS escaped FOR TESTING.
    METHODS alignment FOR TESTING.
    METHODS alignment_unknown FOR TESTING.
    METHODS style FOR TESTING.
    METHODS headings FOR TESTING.
    METHODS page_break FOR TESTING.
    METHODS markup FOR TESTING.
    METHODS markup_nested FOR TESTING.
    METHODS line_breaks FOR TESTING.
    METHODS no_markup FOR TESTING.
    METHODS read_back FOR TESTING.

ENDCLASS.


CLASS ltcl_text IMPLEMENTATION.

  METHOD body.

    result = substring_before( val = substring_after( val = zabaputil_cl_util_docx_pkg=>load( doc->render( ) )->get_text( `word/document.xml` )
                                                      sub = `<w:body>` )
                               sub = `<w:sectPr>` ).

  ENDMETHOD.

  METHOD paragraph.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Dear Example AG,</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( `Dear Example AG,` ) ) ).

  ENDMETHOD.

  METHOD escaped.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">A &amp; B &lt; C &gt; D</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( `A & B < C > D` ) ) ).

  ENDMETHOD.

  METHOD alignment.

    DATA(lv_body) = body( zabaputil_cl_util_docx=>create( )->paragraph( text      = `a`
                                                                         alignment = `center` )->paragraph(
                                                                         text      = `b`
                                                                         alignment = zabaputil_cl_util_docx_doc=>cs_alignment-right )->paragraph(
                                                                         text      = `c`
                                                                         alignment = `JUSTIFY` ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>*<w:jc w:val="right"/>*<w:jc w:val="both"/>*` ).

  ENDMETHOD.

  METHOD alignment_unknown.

    TRY.
        zabaputil_cl_util_docx=>create( )->paragraph( text      = `a`
                                                      alignment = `middle` ).
        cl_abap_unit_assert=>fail( `no exception for an alignment that is none` ).
      CATCH zabaputil_cx_util_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*middle*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD style.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:pPr><w:pStyle w:val="Title"/><w:jc w:val="center"/></w:pPr>`
           && `<w:r><w:t xml:space="preserve">Delivery note</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( text      = `Delivery note`
                                                                   style     = zabaputil_cl_util_docx_doc=>cs_style-title
                                                                   alignment = `center` ) ) ).

  ENDMETHOD.

  METHOD headings.

    DATA(lv_body) = body( zabaputil_cl_util_docx=>create( )->heading( `One` )->heading( text  = `Two`
                                                                                          level = 2 )->heading(
                                                                                          text  = `Nine`
                                                                                          level = 9 ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>*One*<w:pStyle w:val="Heading2"/>*Two*`
           && `<w:pStyle w:val="Heading3"/>*Nine*` ).

  ENDMETHOD.

  METHOD page_break.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->page_break( ) ) ).

  ENDMETHOD.

  METHOD markup.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bold</w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">, </w:t></w:r>`
           && `<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">italic</w:t></w:r>`
           && `<w:r><w:t xml:space="preserve"> and </w:t></w:r>`
           && `<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">underlined</w:t></w:r>`
           && `<w:r><w:t xml:space="preserve"> word.</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( `A <b>bold</b>, <I>italic</I> and <u>underlined</u> word.` ) ) ).

  ENDMETHOD.

  METHOD markup_nested.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">a</w:t></w:r>`
           && `<w:r><w:rPr><w:b/><w:i/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">b</w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">c</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( `<b>a<i><u>b</u></i>c</b>` ) ) ).

  ENDMETHOD.

  METHOD line_breaks.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">a</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">b</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">c</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">d</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( |a<br>b<br/>c\r\nd| ) ) ).

  ENDMETHOD.

  METHOD no_markup.

    " a < of no tag of the markup is text
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">1 &lt; 2 &lt;p&gt; &lt;bold&gt;</w:t></w:r></w:p>`
        act = body( zabaputil_cl_util_docx=>create( )->paragraph( `1 < 2 <p> <bold>` ) ) ).

  ENDMETHOD.

  METHOD read_back.

    DATA(lv_docx) = zabaputil_cl_util_docx=>create( )->paragraph( text  = `Delivery note`
                                                                  style = zabaputil_cl_util_docx_doc=>cs_style-title
                                                   )->heading( `ACME GmbH`
                                                   )->paragraph( `Order <b>4711</b>`
                                                   )->render( ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabaputil_cl_util_docx_reader=>ty_t_paragraph( ( text = `Delivery note` style = `Title` )
                                                                   ( text = `ACME GmbH`     style = `heading 1` )
                                                                   ( text = `Order 4711`    style = `Normal` ) )
        act = zabaputil_cl_util_docx=>read( lv_docx )->paragraphs( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    INSERT VALUE #( name = `doc-empty`
                    docx = zabaputil_cl_util_docx=>create( )->render( )
                    text = VALUE #( ( `` ) ) ) INTO TABLE result.
    " a statement per call: the downport writes a chain of calls on one line
    DATA(lo_doc) = zabaputil_cl_util_docx=>create( ).
    lo_doc->paragraph( text      = `Delivery note`
                       style     = zabaputil_cl_util_docx_doc=>cs_style-title
                       alignment = `center` ).
    lo_doc->heading( `ACME GmbH` ).
    lo_doc->heading( text  = `Example AG`
                     level = 2 ).
    lo_doc->heading( text  = `Items`
                     level = 3 ).
    lo_doc->paragraph( `A <b>bold</b>, <i>italic</i> and <u>underlined</u> <b><i>word</i></b> & more.` ).
    lo_doc->paragraph( text      = `Main Street 1<br>Example Town`
                       alignment = `right` ).
    lo_doc->page_break( ).
    lo_doc->paragraph( text      = `On the second page.`
                       alignment = `justify` ).
    INSERT VALUE #( name = `doc-text`
                    docx = lo_doc->render( )
                    text = VALUE #( ( `Delivery note` ) ( `ACME GmbH` ) ( `Example AG` ) ( `Items` )
                                    ( `A bold, italic and underlined word & more.` )
                                    ( `Main Street 1\nExample Town` )
                                    ( `` )
                                    ( `On the second page.` ) ) ) INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_reads.

    LOOP AT documents( ) INTO DATA(ls_document).
      cl_abap_unit_assert=>assert_not_initial( act = zabaputil_cl_util_docx=>read( ls_document-docx )->paragraphs( )
                                               msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
