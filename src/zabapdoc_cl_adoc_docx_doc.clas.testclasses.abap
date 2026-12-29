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
      ty_t_document TYPE STANDARD TABLE OF ty_s_document WITH DEFAULT KEY.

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

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp1 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA temp2 LIKE LINE OF temp1.
    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    FIELD-SYMBOLS <temp3> LIKE LINE OF lt_rel.
    DATA temp4 LIKE sy-tabix.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) ).

    CLEAR temp1.
    temp2-name = `_rels/.rels`.
    temp2-content_type = zabapdoc_cl_adoc_docx_pkg=>ct_relationships.
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `word/document.xml`.
    temp2-content_type = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_main.
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `word/_rels/document.xml.rels`.
    temp2-content_type = zabapdoc_cl_adoc_docx_pkg=>ct_relationships.
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `word/styles.xml`.
    temp2-content_type = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_styles.
    INSERT temp2 INTO TABLE temp1.
    cl_abap_unit_assert=>assert_equals(
        exp = temp1
        act = lo_pkg->parts( ) ).
    lt_rel = lo_pkg->rels( `word/document.xml` ).
    temp4 = sy-tabix.
    READ TABLE lt_rel WITH KEY type = zabapdoc_cl_adoc_docx_doc=>cs_part-rel_styles ASSIGNING <temp3>.
    sy-tabix = temp4.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `word/styles.xml`
                                        act = <temp3>-part ).

  ENDMETHOD.

  METHOD page_a4.

    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) )->get_text( `word/document.xml` )
        exp = `*<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>*</w:sectPr></w:body>*` ).

  ENDMETHOD.

  METHOD styles.

    DATA lv_xml TYPE string.
    DATA temp1 TYPE string_table.
    DATA temp5 LIKE temp1.
    DATA lv_style LIKE LINE OF temp5.
    lv_xml = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) )->get_text( `word/styles.xml` ).

    CLEAR temp1.
    INSERT `w:styleId="Normal"><w:name w:val="Normal"/>` INTO TABLE temp1.
    INSERT `w:styleId="Title"><w:name w:val="Title"/>` INTO TABLE temp1.
    INSERT `w:styleId="Heading1"><w:name w:val="heading 1"/>` INTO TABLE temp1.
    INSERT `w:styleId="Heading2"><w:name w:val="heading 2"/>` INTO TABLE temp1.
    INSERT `w:styleId="Heading3"><w:name w:val="heading 3"/>` INTO TABLE temp1.
    INSERT `w:styleId="TableGrid"><w:name w:val="Table Grid"/>` INTO TABLE temp1.
    INSERT `<w:rFonts w:ascii="Arial"` INTO TABLE temp1.
    temp5 = temp1.
    LOOP AT temp5 INTO lv_style.
      cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                           exp = |*{ lv_style }*| ).
    ENDLOOP.

  ENDMETHOD.

  METHOD empty_body.

    DATA temp6 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph.
    DATA temp7 LIKE LINE OF temp6.
    CLEAR temp6.
    temp7-text = ``.
    temp7-style = `Normal`.
    INSERT temp7 INTO TABLE temp6.
    cl_abap_unit_assert=>assert_equals(
        exp = temp6
        act = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->render( ) )->paragraphs( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_text DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! The body of a rendered document, between w:body and w:sectPr
    CLASS-METHODS body
      IMPORTING
        !doc          TYPE REF TO zabapdoc_cl_adoc_docx_doc
      RETURNING
        VALUE(result) TYPE string.

  PRIVATE SECTION.

    METHODS paragraph FOR TESTING.
    METHODS escaped FOR TESTING.
    METHODS tab FOR TESTING.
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

    result = substring_before( val = substring_after( val = zabapdoc_cl_adoc_docx_pkg=>load( doc->render( ) )->get_text( `word/document.xml` )
                                                      sub = `<w:body>` )
                               sub = `<w:sectPr>` ).

  ENDMETHOD.

  METHOD paragraph.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Dear Example AG,</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( `Dear Example AG,` ) ) ).

  ENDMETHOD.

  METHOD escaped.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">A &amp; B &lt; C &gt; D</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( `A & B < C > D` ) ) ).

  ENDMETHOD.

  METHOD tab.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Total</w:t><w:tab/><w:t xml:space="preserve">7</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( |Total\t7| ) ) ).

  ENDMETHOD.

  METHOD alignment.

    DATA lv_body TYPE string.
    lv_body = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( text      = `a`
                                                                       alignment = `center` )->paragraph(
                                                                       text      = `b`
                                                                       alignment = zabapdoc_cl_adoc_docx_doc=>cs_alignment-right )->paragraph(
                                                                       text      = `c`
                                                                       alignment = `JUSTIFY` ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>*<w:jc w:val="right"/>*<w:jc w:val="both"/>*` ).

  ENDMETHOD.

  METHOD alignment_unknown.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    TRY.
        zabapdoc_cl_adoc_docx=>create( )->paragraph( text      = `a`
                                                     alignment = `middle` ).
        cl_abap_unit_assert=>fail( `no exception for an alignment that is none` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*middle*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD style.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:pPr><w:pStyle w:val="Title"/><w:jc w:val="center"/></w:pPr>`
           && `<w:r><w:t xml:space="preserve">Delivery note</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( text      = `Delivery note`
                                                                 style     = zabapdoc_cl_adoc_docx_doc=>cs_style-title
                                                                 alignment = `center` ) ) ).

  ENDMETHOD.

  METHOD headings.

    DATA lv_body TYPE string.
    lv_body = body( zabapdoc_cl_adoc_docx=>create( )->heading( `One` )->heading( text  = `Two`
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
        act = body( zabapdoc_cl_adoc_docx=>create( )->page_break( ) ) ).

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
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( `A <b>bold</b>, <I>italic</I> and <u>underlined</u> word.` ) ) ).

  ENDMETHOD.

  METHOD markup_nested.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">a</w:t></w:r>`
           && `<w:r><w:rPr><w:b/><w:i/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">b</w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">c</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( `<b>a<i><u>b</u></i>c</b>` ) ) ).

  ENDMETHOD.

  METHOD line_breaks.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">a</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">b</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">c</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">d</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( |a<br>b<br/>c\r\nd| ) ) ).
    " a carriage return alone is a line break too, as it is in a value of a template
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">a</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">b</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( |a\rb| ) ) ).

  ENDMETHOD.

  METHOD no_markup.

    " a < of no tag of the markup is text
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">1 &lt; 2 &lt;p&gt; &lt;bold&gt;</w:t></w:r></w:p>`
        act = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( `1 < 2 <p> <bold>` ) ) ).

  ENDMETHOD.

  METHOD read_back.

    DATA lv_docx TYPE xstring.
    DATA temp8 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph.
    DATA temp9 LIKE LINE OF temp8.
    lv_docx = zabapdoc_cl_adoc_docx=>create( )->paragraph( text  = `Delivery note`
                                                                 style = zabapdoc_cl_adoc_docx_doc=>cs_style-title
                                                  )->heading( `ACME GmbH`
                                                  )->paragraph( `Order <b>4711</b>`
                                                  )->render( ).

    CLEAR temp8.
    temp9-text = `Delivery note`.
    temp9-style = `Title`.
    INSERT temp9 INTO TABLE temp8.
    temp9-text = `ACME GmbH`.
    temp9-style = `heading 1`.
    INSERT temp9 INTO TABLE temp8.
    temp9-text = `Order 4711`.
    temp9-style = `Normal`.
    INSERT temp9 INTO TABLE temp8.
    cl_abap_unit_assert=>assert_equals(
        exp = temp8
        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->paragraphs( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_table DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    TYPES:
      BEGIN OF ty_s_item,
        posnr TYPE n LENGTH 6,
        matnr TYPE string,
        menge TYPE p LENGTH 8 DECIMALS 3,
        datum TYPE d,
        price TYPE i,
      END OF ty_s_item,
      ty_t_item TYPE STANDARD TABLE OF ty_s_item WITH DEFAULT KEY,
      BEGIN OF ty_s_deep,
        matnr   TYPE string,
        serials TYPE string_table,
        menge   TYPE i,
      END OF ty_s_deep,
      ty_t_deep TYPE STANDARD TABLE OF ty_s_deep WITH DEFAULT KEY,
      BEGIN OF ty_s_serials,
        serials TYPE string_table,
      END OF ty_s_serials,
      ty_t_serials TYPE STANDARD TABLE OF ty_s_serials WITH DEFAULT KEY.

    "! Two items
    CLASS-METHODS items
      RETURNING
        VALUE(result) TYPE ty_t_item.

  PRIVATE SECTION.

    METHODS columns_and_rows FOR TESTING.
    METHODS tables_in_a_row FOR TESTING.
    METHODS titles FOR TESTING.
    METHODS widths FOR TESTING.
    METHODS alignments FOR TESTING.
    METHODS alignment_unknown FOR TESTING.
    METHODS formats FOR TESTING.
    METHODS no_markup_in_values FOR TESTING.
    METHODS line_breaks FOR TESTING.
    METHODS width_initial FOR TESTING.
    METHODS scalars FOR TESTING.
    METHODS empty FOR TESTING.
    METHODS titles_without_rows FOR TESTING.
    METHODS no_column FOR TESTING.
    METHODS read_back FOR TESTING.

ENDCLASS.


CLASS ltcl_table IMPLEMENTATION.

  METHOD items.

    DATA temp10 TYPE ltcl_table=>ty_t_item.
    DATA temp11 LIKE LINE OF temp10.
    CLEAR temp10.
    temp11-posnr = `000010`.
    temp11-matnr = `A-100`.
    temp11-menge = `3.5`.
    temp11-datum = `20270104`.
    temp11-price = 1200.
    INSERT temp11 INTO TABLE temp10.
    temp11-posnr = `000020`.
    temp11-matnr = `B-200`.
    temp11-menge = `12`.
    temp11-datum = `20270211`.
    temp11-price = 35.
    INSERT temp11 INTO TABLE temp10.
    result = temp10.

  ENDMETHOD.

  METHOD columns_and_rows.

    DATA lv_body TYPE string.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( items( ) ) ).

    cl_abap_unit_assert=>assert_equals( exp = 2
                                        act = count( val = lv_body
                                                     sub = `<w:tr>` ) ).
    cl_abap_unit_assert=>assert_equals( exp = 10
                                        act = count( val = lv_body
                                                     sub = `<w:tc>` ) ).
    " the 160 mm between the margins, in five columns of 32 mm
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9070" w:type="dxa"/>*`
           && `<w:tblGrid><w:gridCol w:w="1814"/>*</w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/>*` ).
    " a paragraph behind a table that ends the body
    cl_abap_unit_assert=>assert_char_cp( act = lv_body
                                         exp = `*</w:tbl><w:p/>` ).

  ENDMETHOD.

  METHOD tables_in_a_row.

    " Word shows two tables without a paragraph between them as one table
    DATA lo_doc TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA lv_body TYPE string.
    lo_doc = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->table( items( ) ).
    lo_doc->table( items( ) ).
    lv_body = ltcl_text=>body( lo_doc ).
    cl_abap_unit_assert=>assert_equals( exp = 0
                                        act = count( val = lv_body
                                                     sub = `</w:tbl><w:tbl>` ) ).
    cl_abap_unit_assert=>assert_equals( exp = 2
                                        act = count( val = lv_body
                                                     sub = `</w:tbl><w:p/>` ) ).

  ENDMETHOD.

  METHOD titles.

    DATA temp12 TYPE string_table.
    DATA lv_body TYPE string.
    CLEAR temp12.
    INSERT `Item` INTO TABLE temp12.
    INSERT `Material` INTO TABLE temp12.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data   = items( )
                                         titles = temp12 ) ).

    " a header row, repeated on every page; titles missing at the end are empty
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*</w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>*<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Item</w:t>*`
           && `Material</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/></w:tcPr><w:p></w:p></w:tc>*` ).

  ENDMETHOD.

  METHOD widths.

    DATA temp14 TYPE zabapdoc_cl_adoc_docx_doc=>ty_t_mm.
    DATA lv_body TYPE string.
    CLEAR temp14.
    INSERT `15` INTO TABLE temp14.
    INSERT `40.5` INTO TABLE temp14.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data   = items( )
                                         widths = temp14 ) ).

    " 15 mm and 40.5 mm; the others share the 160 mm as if no width were given
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*<w:tblGrid><w:gridCol w:w="850"/><w:gridCol w:w="2296"/><w:gridCol w:w="1814"/>*` ).

  ENDMETHOD.

  METHOD alignments.

    DATA temp16 TYPE string_table.
    DATA lv_body TYPE string.
    CLEAR temp16.
    INSERT `CENTER` INTO TABLE temp16.
    INSERT `` INTO TABLE temp16.
    INSERT `left` INTO TABLE temp16.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data       = items( )
                                         alignments = temp16 ) ).

    " the first centred, the quantity left as asked, the price right as a number
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:tbl>*<w:tr><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr>*`
           && `A-100*3*</w:tc><w:tc>*</w:tc><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="right"/>*` ).

  ENDMETHOD.

  METHOD alignment_unknown.
        DATA temp18 TYPE string_table.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    TRY.
        CLEAR temp18.
        INSERT `justify` INTO TABLE temp18.
        zabapdoc_cl_adoc_docx=>create( )->table( data       = items( )
                                                 alignments = temp18 ).
        cl_abap_unit_assert=>fail( `no exception for an alignment that is none` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*justify*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD formats.

    DATA lv_date TYPE d VALUE `20270104`.
    DATA lt_item TYPE ltcl_table=>ty_t_item.
    DATA ls_item LIKE LINE OF lt_item.
    FIELD-SYMBOLS <temp3> LIKE LINE OF lt_item.
    DATA temp4 LIKE sy-tabix.
    DATA lt_table TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_tables.
    DATA temp20 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_row.
    FIELD-SYMBOLS <temp5> LIKE LINE OF lt_table.
    DATA temp6 LIKE sy-tabix.
    FIELD-SYMBOLS <temp1> LIKE LINE OF <temp5>.
    DATA temp2 LIKE sy-tabix.
    lt_item = items( ).
    temp4 = sy-tabix.
    READ TABLE lt_item INDEX 1 ASSIGNING <temp3>.
    sy-tabix = temp4.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_item = <temp3>.
    lt_table = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->table( items( ) )->render( ) )->tables( ).

    CLEAR temp20.
    INSERT `000010` INTO TABLE temp20.
    INSERT `A-100` INTO TABLE temp20.
    INSERT zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-menge ) INTO TABLE temp20.
    INSERT zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_date ) INTO TABLE temp20.
    INSERT zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-price ) INTO TABLE temp20.
    temp6 = sy-tabix.
    READ TABLE lt_table INDEX 1 ASSIGNING <temp5>.
    sy-tabix = temp6.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    temp2 = sy-tabix.
    READ TABLE <temp5> INDEX 1 ASSIGNING <temp1>.
    sy-tabix = temp2.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals(
        exp = temp20
        act = <temp1> ).

  ENDMETHOD.

  METHOD line_breaks.

    " in a title as in a value; also one at the end, and the blank before it stays
    DATA temp22 TYPE string_table.
    DATA temp7 LIKE LINE OF temp22.
    DATA temp8 TYPE string_table.
    DATA temp3 LIKE LINE OF temp8.
    DATA lv_body TYPE string.
    CLEAR temp22.
    temp7 = |a \n|.
    INSERT temp7 INTO TABLE temp22.
    CLEAR temp8.
    temp3 = |Net\nweight|.
    INSERT temp3 INTO TABLE temp8.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data   = temp22
                                         titles = temp8 ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Net</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">weight</w:t></w:r></w:p>*`
           && `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:r><w:br/></w:r></w:p>*` ).

  ENDMETHOD.

  METHOD width_initial.

    " only the second column has a width: the first is not one of 0 mm
    DATA temp24 TYPE zabapdoc_cl_adoc_docx_doc=>ty_t_mm.
    CLEAR temp24.
    INSERT `0` INTO TABLE temp24.
    INSERT `40.5` INTO TABLE temp24.
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = items( )
                                                                        widths = temp24 ) )
        exp = `*<w:tblGrid><w:gridCol w:w="1814"/><w:gridCol w:w="2296"/><w:gridCol w:w="1814"/>*` ).

  ENDMETHOD.

  METHOD no_markup_in_values.

    TYPES: BEGIN OF ty_s_text,
             text TYPE string,
           END OF ty_s_text,
           ty_t_text TYPE STANDARD TABLE OF ty_s_text WITH DEFAULT KEY.

    DATA temp26 TYPE ty_t_text.
    DATA temp27 LIKE LINE OF temp26.
    DATA lv_body TYPE string.
    CLEAR temp26.
    temp27-text = |<b>not bold</b> & more\nsecond line|.
    INSERT temp27 INTO TABLE temp26.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         temp26 ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*<w:r><w:t xml:space="preserve">&lt;b&gt;not bold&lt;/b&gt; &amp; more</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">second line</w:t></w:r>*` ).

  ENDMETHOD.

  METHOD scalars.

    DATA temp28 TYPE string_table.
    DATA lt_table TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_tables.
    DATA temp30 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_tables.
    DATA temp10 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_table.
    DATA temp4 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_row.
    DATA temp6 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_row.
    CLEAR temp28.
    INSERT `a` INTO TABLE temp28.
    INSERT `b` INTO TABLE temp28.
    lt_table = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->table(
                                                       temp28 )->render( ) )->tables( ).

    CLEAR temp30.
    CLEAR temp10.
    CLEAR temp4.
    INSERT `a` INTO TABLE temp4.
    INSERT temp4 INTO TABLE temp10.
    CLEAR temp6.
    INSERT `b` INTO TABLE temp6.
    INSERT temp6 INTO TABLE temp10.
    INSERT temp10 INTO TABLE temp30.
    cl_abap_unit_assert=>assert_equals(
        exp = temp30
        act = lt_table ).

  ENDMETHOD.

  METHOD empty.

    DATA lt_item TYPE ty_t_item.
    DATA temp32 TYPE string_table.

    " no rows, no titles: no table
    cl_abap_unit_assert=>assert_equals( exp = `<w:p/>`
                                        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( lt_item ) ) ).
    " titles: the header row alone
    CLEAR temp32.
    INSERT `Item` INTO TABLE temp32.
    cl_abap_unit_assert=>assert_equals(
        exp = 1
        act = count( val = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = lt_item
                                                                                     titles = temp32 ) )
                     sub = `<w:tr>` ) ).

  ENDMETHOD.

  METHOD titles_without_rows.

    DATA lt_deep TYPE ty_t_deep.

    " a component that is a table is no column - with rows and without them
    DATA temp34 TYPE string_table.
    DATA lt_title LIKE temp34.
    DATA temp36 TYPE ltcl_table=>ty_s_deep.
    CLEAR temp34.
    INSERT `Material` INTO TABLE temp34.
    INSERT `Quantity` INTO TABLE temp34.
    lt_title = temp34.
    cl_abap_unit_assert=>assert_equals(
        exp = 2
        act = count( val = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = lt_deep
                                                                                     titles = lt_title ) )
                     sub = `<w:tc>` ) ).
    CLEAR temp36.
    temp36-matnr = `A-100`.
    temp36-menge = 3.
    INSERT temp36 INTO TABLE lt_deep.
    cl_abap_unit_assert=>assert_equals(
        exp = 4
        act = count( val = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = lt_deep
                                                                                     titles = lt_title ) )
                     sub = `<w:tc>` ) ).

  ENDMETHOD.

  METHOD no_column.
        DATA temp37 TYPE ty_t_serials.
        DATA temp38 LIKE LINE OF temp37.
        DATA temp12 TYPE string_table.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    " rows of nothing but a table have no value to show
    TRY.
        CLEAR temp37.
        CLEAR temp12.
        INSERT `S1` INTO TABLE temp12.
        temp38-serials = temp12.
        INSERT temp38 INTO TABLE temp37.
        zabapdoc_cl_adoc_docx=>create( )->table( temp37 ).
        cl_abap_unit_assert=>fail( `no exception for a table without a column` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `DOCX_CREATE*no column*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD read_back.

    DATA temp39 TYPE string_table.
    DATA lt_table TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_tables.
    FIELD-SYMBOLS <temp41> LIKE LINE OF lt_table.
    DATA temp42 LIKE sy-tabix.
    DATA temp43 TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_row.
    FIELD-SYMBOLS <temp14> LIKE LINE OF lt_table.
    DATA temp15 LIKE sy-tabix.
    FIELD-SYMBOLS <temp8> LIKE LINE OF <temp14>.
    DATA temp9 LIKE sy-tabix.
    CLEAR temp39.
    INSERT `Item` INTO TABLE temp39.
    INSERT `Material` INTO TABLE temp39.
    lt_table = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->table(
                                                       data   = items( )
                                                       titles = temp39 )->render( ) )->tables( ).

    temp42 = sy-tabix.
    READ TABLE lt_table INDEX 1 ASSIGNING <temp41>.
    sy-tabix = temp42.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = lines( <temp41> ) ).
    CLEAR temp43.
    INSERT `Item` INTO TABLE temp43.
    INSERT `Material` INTO TABLE temp43.
    INSERT `` INTO TABLE temp43.
    INSERT `` INTO TABLE temp43.
    INSERT `` INTO TABLE temp43.
    temp15 = sy-tabix.
    READ TABLE lt_table INDEX 1 ASSIGNING <temp14>.
    sy-tabix = temp15.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    temp9 = sy-tabix.
    READ TABLE <temp14> INDEX 1 ASSIGNING <temp8>.
    sy-tabix = temp9.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = temp43
                                        act = <temp8> ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_list DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    METHODS bullets FOR TESTING.
    METHODS numbered_restart FOR TESTING.
    METHODS numbering_part FOR TESTING.
    METHODS no_list_no_part FOR TESTING.
    METHODS empty FOR TESTING.

ENDCLASS.


CLASS ltcl_list IMPLEMENTATION.

  METHOD bullets.

    DATA temp45 TYPE string_table.
    CLEAR temp45.
    INSERT `first` INTO TABLE temp45.
    INSERT `<b>second</b>` INTO TABLE temp45.
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>`
           && `<w:r><w:t xml:space="preserve">first</w:t></w:r></w:p>`
           && `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">second</w:t></w:r></w:p>`
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->list( temp45 ) ) ).

  ENDMETHOD.

  METHOD numbered_restart.

    DATA lo_doc TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp47 TYPE string_table.
    DATA temp49 TYPE string_table.
    DATA temp51 TYPE string_table.
    DATA lv_body TYPE string.
    DATA temp16 TYPE string_table.
    DATA temp53 LIKE temp16.
    DATA lv_item LIKE LINE OF temp53.
      DATA temp1 TYPE xsdboolean.
    lo_doc = zabapdoc_cl_adoc_docx=>create( ).
    CLEAR temp47.
    INSERT `a` INTO TABLE temp47.
    INSERT `b` INTO TABLE temp47.
    lo_doc->list( t_text   = temp47
                  numbered = abap_true ).
    CLEAR temp49.
    INSERT `c` INTO TABLE temp49.
    lo_doc->list( temp49 ).
    CLEAR temp51.
    INSERT `d` INTO TABLE temp51.
    lo_doc->list( t_text   = temp51
                  numbered = abap_true ).

    " a w:num per list: the numbered ones on the definition of numbers, starting at 1
    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( lo_doc->render( ) )->get_text( `word/numbering.xml` )
        exp = `*<w:num w:numId="1"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`
           && `<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>`
           && `<w:num w:numId="3"><w:abstractNumId w:val="1"/><w:lvlOverride*</w:num></w:numbering>` ).
    lv_body = ltcl_text=>body( lo_doc ).
    CLEAR temp16.
    INSERT `<w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">b<` INTO TABLE temp16.
    INSERT `<w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">c<` INTO TABLE temp16.
    INSERT `<w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">d<` INTO TABLE temp16.
    temp53 = temp16.
    LOOP AT temp53 INTO lv_item.
      temp1 = boolc( find( val = lv_body
sub = lv_item ) >= 0 ).
      cl_abap_unit_assert=>assert_true( act = temp1
                                        msg = lv_item ).
    ENDLOOP.

  ENDMETHOD.

  METHOD numbering_part.

    DATA temp54 TYPE string_table.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    FIELD-SYMBOLS <temp56> LIKE LINE OF lt_part.
    DATA temp57 LIKE sy-tabix.
    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    FIELD-SYMBOLS <temp58> LIKE LINE OF lt_rel.
    DATA temp59 LIKE sy-tabix.
    CLEAR temp54.
    INSERT `a` INTO TABLE temp54.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->list( temp54 )->render( ) ).

    lt_part = lo_pkg->parts( ).
    temp57 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/numbering.xml` ASSIGNING <temp56>.
    sy-tabix = temp57.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_numbering
                                        act = <temp56>-content_type ).
    lt_rel = lo_pkg->rels( `word/document.xml` ).
    temp59 = sy-tabix.
    READ TABLE lt_rel WITH KEY type = zabapdoc_cl_adoc_docx_doc=>cs_part-rel_numbering ASSIGNING <temp58>.
    sy-tabix = temp59.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `word/numbering.xml`
                                        act = <temp58>-part ).
    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/numbering.xml` )
                                         exp = `*<w:numFmt w:val="bullet"/><w:lvlText w:val="&##8226;"/>*` ).

  ENDMETHOD.

  METHOD no_list_no_part.

    cl_abap_unit_assert=>assert_false(
        zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->paragraph( `a` )->render( ) )->has( `word/numbering.xml` ) ).

  ENDMETHOD.

  METHOD empty.

    DATA temp60 TYPE string_table.
    CLEAR temp60.
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p/>`
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->list( temp60 ) ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_image DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! A PNG of 6 x 3 pixels, made for the tests
    CLASS-METHODS png
      RETURNING
        VALUE(result) TYPE xstring.

    "! A JPEG of 8 x 8 pixels, made for the tests
    CLASS-METHODS jpeg
      RETURNING
        VALUE(result) TYPE xstring.

  PRIVATE SECTION.

    METHODS png_in_its_paragraph FOR TESTING.
    METHODS parts_and_relationships FOR TESTING.
    METHODS size_in_mm FOR TESTING.
    METHODS size_by_pixels FOR TESTING.
    METHODS size_fits_the_page FOR TESTING.
    METHODS size_by_proportion FOR TESTING.
    METHODS jpeg_size FOR TESTING.
    METHODS jpeg_fill_bytes FOR TESTING.
    METHODS no_image FOR TESTING.
    METHODS size_out_of_range FOR TESTING.

ENDCLASS.


CLASS ltcl_image IMPLEMENTATION.

  METHOD png.

    DATA lv_hex TYPE string.
    lv_hex = `89504E470D0A1A0A0000000D49484452000000060000000308020000003F63E9AC000000144944415478DA63145960C3800A`.
    lv_hex = lv_hex && `98183000162100344C00F661E5AE260000000049454E44AE426082`.
    result = lv_hex.

  ENDMETHOD.

  METHOD jpeg.

    DATA lv_hex TYPE string.
    lv_hex = `FFD8FFE000104A46494600010100000100010000FFDB0043000D090A0B0A080D0B0A0B0E0E0D0F13201513121213271C1E17`.
    lv_hex = lv_hex && `202E2931302E292D2C333A4A3E333646372C2D405741464C4E525352323E5A615A50604A51524FFFDB0043010E0E0E131113`.
    lv_hex = lv_hex && `261515264F352D354F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F4F`.
    lv_hex = lv_hex && `4F4F4F4F4F4F4F4FFFC00011080008000803012200021101031101FFC4001F00000105010101010101000000000000000001`.
    lv_hex = lv_hex && `02030405060708090A0BFFC400B5100002010303020403050504040000017D01020300041105122131410613516107227114`.
    lv_hex = lv_hex && `328191A1082342B1C11552D1F02433627282090A161718191A25262728292A3435363738393A434445464748494A53545556`.
    lv_hex = lv_hex && `5758595A636465666768696A737475767778797A838485868788898A92939495969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5`.
    lv_hex = lv_hex && `B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE1E2E3E4E5E6E7E8E9EAF1F2F3F4F5F6F7F8F9FAFFC4001F010003`.
    lv_hex = lv_hex && `0101010101010101010000000000000102030405060708090A0BFFC400B51100020102040403040705040400010277000102`.
    lv_hex = lv_hex && `031104052131061241510761711322328108144291A1B1C109233352F0156272D10A162434E125F11718191A262728292A35`.
    lv_hex = lv_hex && `363738393A434445464748494A535455565758595A636465666768696A737475767778797A82838485868788898A92939495`.
    lv_hex = lv_hex && `969798999AA2A3A4A5A6A7A8A9AAB2B3B4B5B6B7B8B9BAC2C3C4C5C6C7C8C9CAD2D3D4D5D6D7D8D9DAE2E3E4E5E6E7E8E9EA`.
    lv_hex = lv_hex && `F2F3F4F5F6F7F8F9FAFFDA000C03010002110311003F00C8861F2B77CD9CFB514515E6D5AB3AD3739BBB67D353A71A515082`.
    lv_hex = lv_hex && `B247FFD9`.
    result = lv_hex.

  ENDMETHOD.

  METHOD png_in_its_paragraph.

    DATA lv_body TYPE string.
    lv_body = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( content = png( )
                                                                              width   = 30
                                                                              height  = 15 ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:p><w:r><w:drawing><wp:inline *><wp:extent cx="1080000" cy="540000"/>`
           && `<wp:docPr id="1" name="Picture 1"/>*<a:blip r:embed="rIdImage1"/>*</w:drawing></w:r></w:p>` ).

  ENDMETHOD.

  METHOD parts_and_relationships.

    DATA lo_doc TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    FIELD-SYMBOLS <temp61> LIKE LINE OF lt_part.
    DATA temp62 LIKE sy-tabix.
    FIELD-SYMBOLS <temp63> LIKE LINE OF lt_part.
    DATA temp64 LIKE sy-tabix.
    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    FIELD-SYMBOLS <temp65> LIKE LINE OF lt_rel.
    DATA temp66 LIKE sy-tabix.
    lo_doc = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->image( png( ) ).
    lo_doc->image( jpeg( ) ).
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( lo_doc->render( ) ).

    cl_abap_unit_assert=>assert_equals( exp = png( )
                                        act = lo_pkg->get( `word/media/image1.png` ) ).
    cl_abap_unit_assert=>assert_equals( exp = jpeg( )
                                        act = lo_pkg->get( `word/media/image2.jpeg` ) ).
    lt_part = lo_pkg->parts( ).
    temp62 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/media/image1.png` ASSIGNING <temp61>.
    sy-tabix = temp62.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `image/png`
                                        act = <temp61>-content_type ).
    temp64 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/media/image2.jpeg` ASSIGNING <temp63>.
    sy-tabix = temp64.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `image/jpeg`
                                        act = <temp63>-content_type ).
    lt_rel = lo_pkg->rels( `word/document.xml` ).
    temp66 = sy-tabix.
    READ TABLE lt_rel WITH KEY id = `rIdImage2` ASSIGNING <temp65>.
    sy-tabix = temp66.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `word/media/image2.jpeg`
                                        act = <temp65>-part ).
    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/document.xml` )
                                         exp = `*<wp:docPr id="1" *<wp:docPr id="2" *` ).

  ENDMETHOD.

  METHOD size_in_mm.

    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( content = png( )
                                                                        width   = `12.5`
                                                                        height  = 4 ) )
        exp = `*<wp:extent cx="450000" cy="144000"/>*<a:ext cx="450000" cy="144000"/>*` ).

  ENDMETHOD.

  METHOD size_by_pixels.

    " 6 x 3 pixels at 96 dpi
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( png( ) ) )
        exp = `*<wp:extent cx="57150" cy="28575"/>*` ).

  ENDMETHOD.

  METHOD size_fits_the_page.

    " 4000 x 1000 and 100 x 4000 pixels: the width and the height between the margins
    DATA temp67 TYPE xstring.
    DATA temp68 TYPE xstring.
    temp67 = `89504E470D0A1A0A0000000D4948445200000FA0000003E8`.
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( temp67 ) )
        exp = `*<wp:extent cx="5760000" cy="1440000"/>*` ).
    temp68 = `89504E470D0A1A0A0000000D494844520000006400000FA0`.
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( temp68 ) )
        exp = `*<wp:extent cx="222300" cy="8892000"/>*` ).
    " a size that is given stays
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( content = png( )
                                                                        width   = 200 ) )
        exp = `*<wp:extent cx="7200000" cy="3600000"/>*` ).

  ENDMETHOD.

  METHOD size_by_proportion.

    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( content = png( )
                                                                        width   = 60 ) )
        exp = `*<wp:extent cx="2160000" cy="1080000"/>*` ).
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( content = png( )
                                                                        height  = 10 ) )
        exp = `*<wp:extent cx="720000" cy="360000"/>*` ).

  ENDMETHOD.

  METHOD jpeg_size.

    " 8 x 8 pixels, read from the start of frame
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( jpeg( ) ) )
        exp = `*<wp:extent cx="76200" cy="76200"/>*` ).

  ENDMETHOD.

  METHOD jpeg_fill_bytes.

    " a marker may stand behind any number of bytes FF (ITU-T T.81, B.1.1.2)
    DATA temp69 TYPE xstring.
    temp69 = `FFD8FFFFFFC0001108000800080301220002110103110100`.
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( temp69 ) )
        exp = `*<wp:extent cx="76200" cy="76200"/>*` ).

  ENDMETHOD.

  METHOD no_image.
        DATA temp70 TYPE xstring.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    TRY.
        temp70 = `47494638396101000100`.
        zabapdoc_cl_adoc_docx=>create( )->image( temp70 ).
        cl_abap_unit_assert=>fail( `no exception for a GIF` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*no PNG and no JPEG*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD size_out_of_range.
        DATA temp71 TYPE xstring.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    " a PNG header whose width does not fit a number of 4 bytes with a sign
    TRY.
        temp71 = `89504E470D0A1A0A0000000D49484452FFFFFFFF00000003`.
        zabapdoc_cl_adoc_docx=>create( )->image( temp71 ).
        cl_abap_unit_assert=>fail( `no exception for a width out of range` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*size can be read*` ).
    ENDTRY.

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_header_footer DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    METHODS header FOR TESTING.
    METHODS footer_fields FOR TESTING.
    METHODS fields_in_markup FOR TESTING.
    METHODS parts FOR TESTING.
    METHODS none FOR TESTING.
    METHODS replaced FOR TESTING.
    METHODS a_template FOR TESTING.

ENDCLASS.


CLASS ltcl_header_footer IMPLEMENTATION.

  METHOD header.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->header( `ACME <b>GmbH</b>` )->render( ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/header1.xml` )
        exp = `*<w:hdr *><w:p><w:r><w:t xml:space="preserve">ACME </w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">GmbH</w:t></w:r></w:p></w:hdr>` ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/document.xml` )
        exp = `*<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz *` ).

  ENDMETHOD.

  METHOD footer_fields.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->footer(
                                                         text      = `Page {PAGE} of {PAGES}`
                                                         alignment = `center` )->render( ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/footer1.xml` )
        exp = `*<w:ftr *><w:p><w:pPr><w:jc w:val="center"/></w:pPr>`
           && `<w:r><w:t xml:space="preserve">Page </w:t></w:r>`
           && `<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>`
           && `<w:r><w:t xml:space="preserve"> of </w:t></w:r>`
           && `<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>` ).

  ENDMETHOD.

  METHOD fields_in_markup.

    " bold from its start to its end, the fields and what stands behind them too
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->footer(
                                                         `<b>Page {PAGE} of {PAGES}</b> pages` )->render( ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/footer1.xml` )
        exp = `*<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r>`
           && `<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r>`
           && `<w:fldSimple w:instr=" NUMPAGES "><w:r><w:rPr><w:b/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>`
           && `<w:r><w:t xml:space="preserve"> pages</w:t></w:r></w:p></w:ftr>` ).

  ENDMETHOD.

  METHOD parts.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    FIELD-SYMBOLS <temp72> LIKE LINE OF lt_part.
    DATA temp73 LIKE sy-tabix.
    FIELD-SYMBOLS <temp74> LIKE LINE OF lt_part.
    DATA temp75 LIKE sy-tabix.
    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    FIELD-SYMBOLS <temp76> LIKE LINE OF lt_rel.
    DATA temp77 LIKE sy-tabix.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->header( `a` )->footer( `b` )->render( ) ).

    lt_part = lo_pkg->parts( ).
    temp73 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/header1.xml` ASSIGNING <temp72>.
    sy-tabix = temp73.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_header
                                        act = <temp72>-content_type ).
    temp75 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/footer1.xml` ASSIGNING <temp74>.
    sy-tabix = temp75.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_footer
                                        act = <temp74>-content_type ).
    lt_rel = lo_pkg->rels( `word/document.xml` ).
    temp77 = sy-tabix.
    READ TABLE lt_rel WITH KEY type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-footer ASSIGNING <temp76>.
    sy-tabix = temp77.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `word/footer1.xml`
                                        act = <temp76>-part ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/document.xml` )
        exp = `*<w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/>*` ).

  ENDMETHOD.

  METHOD none.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) ).

    cl_abap_unit_assert=>assert_false( lo_pkg->has( `word/header1.xml` ) ).
    cl_abap_unit_assert=>assert_false( lo_pkg->has( `word/footer1.xml` ) ).

  ENDMETHOD.

  METHOD replaced.

    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->header( `first` )->header( `second` )->render( )
                                                )->get_text( `word/header1.xml` )
        exp = `*>second<*` ).

  ENDMETHOD.

  METHOD a_template.

    TYPES: BEGIN OF ty_s_data,
             name TYPE string,
           END OF ty_s_data.

    " a document made here is a template: its header is filled too
    DATA lv_template TYPE xstring.
    DATA temp78 TYPE ty_s_data.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lv_template = zabapdoc_cl_adoc_docx=>create( )->header( `Order for {NAME}, page {PAGE}` )->paragraph( `Dear {NAME},` )->render( ).
    CLEAR temp78.
    temp78-name = `Example AG`.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>fill( template = lv_template
                                                                                 data     = temp78 ) ).

    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/header1.xml` )
                                         exp = `*>Order for Example AG, page <*<w:fldSimple w:instr=" PAGE ">*` ).
    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/document.xml` )
                                         exp = `*>Dear Example AG,<*` ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    DATA temp79 TYPE ltcl_output=>ty_s_document.
    DATA temp18 TYPE string_table.
    DATA lo_doc TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp80 TYPE string_table.
    DATA lt_rows LIKE temp80.
    DATA temp81 TYPE ltcl_table=>ty_t_item.
    DATA ls_item LIKE LINE OF temp81.
      DATA lv_menge TYPE string.
      DATA lv_datum TYPE string.
      DATA lv_price TYPE string.
      DATA temp82 LIKE LINE OF lt_rows.
    DATA lo_table TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp83 TYPE string_table.
    DATA temp20 TYPE zabapdoc_cl_adoc_docx_doc=>ty_t_mm.
    DATA temp10 TYPE string_table.
    DATA temp85 TYPE string_table.
    DATA lt_text LIKE temp85.
    DATA temp87 TYPE ltcl_output=>ty_s_document.
    DATA lo_list TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp88 TYPE string_table.
    DATA temp90 TYPE string_table.
    DATA temp92 TYPE string_table.
    DATA temp94 TYPE ltcl_output=>ty_s_document.
    DATA temp22 TYPE string_table.
    DATA lo_image TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp95 TYPE ltcl_output=>ty_s_document.
    DATA temp24 TYPE string_table.
    DATA lo_pages TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp96 TYPE ltcl_output=>ty_s_document.
    DATA temp26 TYPE string_table.
    DATA temp97 TYPE ltcl_output=>ty_s_document.
    DATA temp28 TYPE string_table.
    CLEAR temp79.
    temp79-name = `doc-empty`.
    temp79-docx = zabapdoc_cl_adoc_docx=>create( )->render( ).
    CLEAR temp18.
    INSERT `` INTO TABLE temp18.
    temp79-text = temp18.
    INSERT temp79 INTO TABLE result.
    " a statement per call: the downport writes a chain of calls on one line
    lo_doc = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->paragraph( text      = `Delivery note`
                       style     = zabapdoc_cl_adoc_docx_doc=>cs_style-title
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
    " the expected rows, each value as the user sees it
    CLEAR temp80.
    lt_rows = temp80.
    temp81 = ltcl_table=>items( ).
    LOOP AT temp81 INTO ls_item.
      lv_menge = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-menge ).
      lv_datum = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-datum ).
      lv_price = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-price ).
      temp82 = |\| { ls_item-posnr } \| { ls_item-matnr } \| { lv_menge } \| { lv_datum } \| { lv_price } \||.
      INSERT temp82 INTO TABLE lt_rows.
    ENDLOOP.
    lo_table = zabapdoc_cl_adoc_docx=>create( ).
    lo_table->heading( `Items` ).
    CLEAR temp83.
    INSERT `Item` INTO TABLE temp83.
    INSERT `Material` INTO TABLE temp83.
    INSERT `Quantity` INTO TABLE temp83.
    INSERT `Date` INTO TABLE temp83.
    INSERT `Price` INTO TABLE temp83.
    CLEAR temp20.
    INSERT `20` INTO TABLE temp20.
    INSERT `50` INTO TABLE temp20.
    INSERT `30` INTO TABLE temp20.
    INSERT `30` INTO TABLE temp20.
    INSERT `30` INTO TABLE temp20.
    CLEAR temp10.
    INSERT `center` INTO TABLE temp10.
    lo_table->table( data       = ltcl_table=>items( )
                     titles     = temp83
                     widths     = temp20
                     alignments = temp10 ).
    CLEAR temp85.
    INSERT `Items` INTO TABLE temp85.
    INSERT `| Item | Material | Quantity | Date | Price |` INTO TABLE temp85.
    lt_text = temp85.
    INSERT LINES OF lt_rows INTO TABLE lt_text.
    INSERT `` INTO TABLE lt_text.
    CLEAR temp87.
    temp87-name = `doc-table`.
    temp87-docx = lo_table->render( ).
    temp87-text = lt_text.
    INSERT temp87 INTO TABLE result.
    lo_list = zabapdoc_cl_adoc_docx=>create( ).
    lo_list->paragraph( `Steps:` ).
    CLEAR temp88.
    INSERT `Unpack` INTO TABLE temp88.
    INSERT `Check the <b>quantity</b>` INTO TABLE temp88.
    INSERT `Sign` INTO TABLE temp88.
    lo_list->list( t_text   = temp88
                   numbered = abap_true ).
    lo_list->paragraph( `Contents:` ).
    CLEAR temp90.
    INSERT `A-100` INTO TABLE temp90.
    INSERT `B-200` INTO TABLE temp90.
    lo_list->list( temp90 ).
    CLEAR temp92.
    INSERT `Again from one` INTO TABLE temp92.
    lo_list->list( t_text   = temp92
                   numbered = abap_true ).
    CLEAR temp94.
    temp94-name = `doc-list`.
    temp94-docx = lo_list->render( ).
    CLEAR temp22.
    INSERT `Steps:` INTO TABLE temp22.
    INSERT `Unpack` INTO TABLE temp22.
    INSERT `Check the quantity` INTO TABLE temp22.
    INSERT `Sign` INTO TABLE temp22.
    INSERT `Contents:` INTO TABLE temp22.
    INSERT `A-100` INTO TABLE temp22.
    INSERT `B-200` INTO TABLE temp22.
    INSERT `Again from one` INTO TABLE temp22.
    temp94-text = temp22.
    INSERT temp94 INTO TABLE result.
    lo_image = zabapdoc_cl_adoc_docx=>create( ).
    lo_image->paragraph( `A PNG of 30 x 15 mm:` ).
    lo_image->image( content = ltcl_image=>png( )
                     width   = 30
                     height  = 15 ).
    lo_image->paragraph( `A JPEG of 20 mm:` ).
    lo_image->image( content = ltcl_image=>jpeg( )
                     width   = 20 ).
    CLEAR temp95.
    temp95-name = `doc-image`.
    temp95-docx = lo_image->render( ).
    CLEAR temp24.
    INSERT `A PNG of 30 x 15 mm:` INTO TABLE temp24.
    INSERT `` INTO TABLE temp24.
    INSERT `A JPEG of 20 mm:` INTO TABLE temp24.
    INSERT `` INTO TABLE temp24.
    temp95-text = temp24.
    INSERT temp95 INTO TABLE result.
    lo_pages = zabapdoc_cl_adoc_docx=>create( ).
    lo_pages->header( text      = `ACME GmbH - <b>Delivery note</b>`
                      alignment = `right` ).
    lo_pages->footer( text      = `<b>Page {PAGE}</b> of {PAGES}`
                      alignment = `center` ).
    lo_pages->paragraph( `First page.` ).
    lo_pages->page_break( ).
    lo_pages->paragraph( `Second page.` ).
    CLEAR temp96.
    temp96-name = `doc-header-footer`.
    temp96-docx = lo_pages->render( ).
    CLEAR temp26.
    INSERT `First page.` INTO TABLE temp26.
    INSERT `` INTO TABLE temp26.
    INSERT `Second page.` INTO TABLE temp26.
    temp96-text = temp26.
    INSERT temp96 INTO TABLE result.
    CLEAR temp97.
    temp97-name = `doc-text`.
    temp97-docx = lo_doc->render( ).
    CLEAR temp28.
    INSERT `Delivery note` INTO TABLE temp28.
    INSERT `ACME GmbH` INTO TABLE temp28.
    INSERT `Example AG` INTO TABLE temp28.
    INSERT `Items` INTO TABLE temp28.
    INSERT `A bold, italic and underlined word & more.` INTO TABLE temp28.
    INSERT `Main Street 1\nExample Town` INTO TABLE temp28.
    INSERT `` INTO TABLE temp28.
    INSERT `On the second page.` INTO TABLE temp28.
    temp97-text = temp28.
    INSERT temp97 INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_reads.

    DATA temp98 TYPE ltcl_output=>ty_t_document.
    DATA ls_document LIKE LINE OF temp98.
    temp98 = documents( ).
    LOOP AT temp98 INTO ls_document.
      cl_abap_unit_assert=>assert_not_initial( act = zabapdoc_cl_adoc_docx=>read( ls_document-docx )->paragraphs( )
                                               msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.

CLASS ltcl_sections DEFINITION FINAL FOR TESTING DURATION SHORT RISK LEVEL HARMLESS.
  PRIVATE SECTION.
    METHODS sections FOR TESTING.
ENDCLASS.
CLASS ltcl_sections IMPLEMENTATION.
  METHOD sections.
    DATA doc TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp99 TYPE zabapdoc_cl_adoc_docx_doc=>ty_sections.
    DATA temp100 LIKE LINE OF temp99.
    DATA temp30 TYPE string_table.
    DATA temp32 TYPE string_table.
    DATA temp34 TYPE string_table.
    DATA pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    doc = zabapdoc_cl_adoc_docx=>create( ).
    CLEAR temp99.
    CLEAR temp100.
    temp100-title = `A`.
    CLEAR temp30.
    INSERT `North` INTO TABLE temp30.
    temp100-paragraphs = temp30.
    CLEAR temp32.
    INSERT `Box 4` INTO TABLE temp32.
    temp100-rows = temp32.
    INSERT temp100 INTO TABLE temp99.
    CLEAR temp100.
    temp100-title = `B`.
    CLEAR temp34.
    INSERT `South` INTO TABLE temp34.
    temp100-paragraphs = temp34.
    INSERT temp100 INTO TABLE temp99.
    doc->sections( temp99 ).
    pkg = zabapdoc_cl_adoc_docx_pkg=>load( doc->render( ) ).
    cl_abap_unit_assert=>assert_char_cp( act = pkg->get_text( `word/document.xml` )
                                         exp = `*North*<w:tbl>*<w:tc><w:tbl>*Box 4*</w:tbl><w:p/></w:tc>*South*` ).
  ENDMETHOD.
ENDCLASS.
