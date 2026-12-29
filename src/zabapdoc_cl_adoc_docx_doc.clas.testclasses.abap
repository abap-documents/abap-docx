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

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_pkg=>ty_t_part(
                  ( name = `_rels/.rels`                  content_type = zabapdoc_cl_adoc_docx_pkg=>ct_relationships )
                  ( name = `word/document.xml`            content_type = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_main )
                  ( name = `word/_rels/document.xml.rels` content_type = zabapdoc_cl_adoc_docx_pkg=>ct_relationships )
                  ( name = `word/styles.xml`              content_type = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_styles ) )
        act = lo_pkg->parts( ) ).
    DATA(lt_rel) = lo_pkg->rels( `word/document.xml` ).
    cl_abap_unit_assert=>assert_equals( exp = `word/styles.xml`
                                        act = lt_rel[ type = zabapdoc_cl_adoc_docx_doc=>cs_part-rel_styles ]-part ).

  ENDMETHOD.

  METHOD page_a4.

    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) )->get_text( `word/document.xml` )
        exp = `*<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>*</w:sectPr></w:body>*` ).

  ENDMETHOD.

  METHOD styles.

    DATA(lv_xml) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) )->get_text( `word/styles.xml` ).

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
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph( ( text = `` style = `Normal` ) )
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

    DATA(lv_body) = body( zabapdoc_cl_adoc_docx=>create( )->paragraph( text      = `a`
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

    TRY.
        zabapdoc_cl_adoc_docx=>create( )->paragraph( text      = `a`
                                                     alignment = `middle` ).
        cl_abap_unit_assert=>fail( `no exception for an alignment that is none` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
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

    DATA(lv_body) = body( zabapdoc_cl_adoc_docx=>create( )->heading( `One` )->heading( text  = `Two`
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

    DATA(lv_docx) = zabapdoc_cl_adoc_docx=>create( )->paragraph( text  = `Delivery note`
                                                                 style = zabapdoc_cl_adoc_docx_doc=>cs_style-title
                                                  )->heading( `ACME GmbH`
                                                  )->paragraph( `Order <b>4711</b>`
                                                  )->render( ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph( ( text = `Delivery note` style = `Title` )
                                                                   ( text = `ACME GmbH`     style = `heading 1` )
                                                                   ( text = `Order 4711`    style = `Normal` ) )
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
      ty_t_item TYPE STANDARD TABLE OF ty_s_item WITH EMPTY KEY,
      BEGIN OF ty_s_deep,
        matnr   TYPE string,
        serials TYPE string_table,
        menge   TYPE i,
      END OF ty_s_deep,
      ty_t_deep TYPE STANDARD TABLE OF ty_s_deep WITH EMPTY KEY,
      BEGIN OF ty_s_serials,
        serials TYPE string_table,
      END OF ty_s_serials,
      ty_t_serials TYPE STANDARD TABLE OF ty_s_serials WITH EMPTY KEY.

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

    result = VALUE #( ( posnr = `000010` matnr = `A-100` menge = `3.5` datum = `20270104` price = 1200 )
                      ( posnr = `000020` matnr = `B-200` menge = `12` datum = `20270211` price = 35 ) ).

  ENDMETHOD.

  METHOD columns_and_rows.

    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( items( ) ) ).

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
    DATA(lo_doc) = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->table( items( ) ).
    lo_doc->table( items( ) ).
    DATA(lv_body) = ltcl_text=>body( lo_doc ).
    cl_abap_unit_assert=>assert_equals( exp = 0
                                        act = count( val = lv_body
                                                     sub = `</w:tbl><w:tbl>` ) ).
    cl_abap_unit_assert=>assert_equals( exp = 2
                                        act = count( val = lv_body
                                                     sub = `</w:tbl><w:p/>` ) ).

  ENDMETHOD.

  METHOD titles.

    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data   = items( )
                                         titles = VALUE #( ( `Item` ) ( `Material` ) ) ) ).

    " a header row, repeated on every page; titles missing at the end are empty
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*</w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>*<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Item</w:t>*`
           && `Material</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/></w:tcPr><w:p></w:p></w:tc>*` ).

  ENDMETHOD.

  METHOD widths.

    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data   = items( )
                                         widths = VALUE #( ( `15` ) ( `40.5` ) ) ) ).

    " 15 mm and 40.5 mm; the others share the 160 mm as if no width were given
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*<w:tblGrid><w:gridCol w:w="850"/><w:gridCol w:w="2296"/><w:gridCol w:w="1814"/>*` ).

  ENDMETHOD.

  METHOD alignments.

    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data       = items( )
                                         alignments = VALUE #( ( `CENTER` ) ( `` ) ( `left` ) ) ) ).

    " the first centred, the quantity left as asked, the price right as a number
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:tbl>*<w:tr><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr>*`
           && `A-100*3*</w:tc><w:tc>*</w:tc><w:tc><w:tcPr><w:tcW w:w="1814" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="right"/>*` ).

  ENDMETHOD.

  METHOD alignment_unknown.

    TRY.
        zabapdoc_cl_adoc_docx=>create( )->table( data       = items( )
                                                 alignments = VALUE #( ( `justify` ) ) ).
        cl_abap_unit_assert=>fail( `no exception for an alignment that is none` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*justify*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD formats.

    DATA lv_date TYPE d VALUE `20270104`.
    DATA(lt_item) = items( ).
    DATA(ls_item) = lt_item[ 1 ].
    DATA(lt_table) = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->table( items( ) )->render( ) )->tables( ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_row(
                  ( `000010` )
                  ( `A-100` )
                  ( zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-menge ) )
                  ( zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_date ) )
                  ( zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-price ) ) )
        act = lt_table[ 1 ][ 1 ] ).

  ENDMETHOD.

  METHOD line_breaks.

    " in a title as in a value; also one at the end, and the blank before it stays
    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         data   = VALUE string_table( ( |a \n| ) )
                                         titles = VALUE #( ( |Net\nweight| ) ) ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Net</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">weight</w:t></w:r></w:p>*`
           && `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:r><w:br/></w:r></w:p>*` ).

  ENDMETHOD.

  METHOD width_initial.

    " only the second column has a width: the first is not one of 0 mm
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = items( )
                                                                        widths = VALUE #( ( `0` ) ( `40.5` ) ) ) )
        exp = `*<w:tblGrid><w:gridCol w:w="1814"/><w:gridCol w:w="2296"/><w:gridCol w:w="1814"/>*` ).

  ENDMETHOD.

  METHOD no_markup_in_values.

    TYPES: BEGIN OF ty_s_text,
             text TYPE string,
           END OF ty_s_text,
           ty_t_text TYPE STANDARD TABLE OF ty_s_text WITH EMPTY KEY.

    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table(
                                         VALUE ty_t_text( ( text = |<b>not bold</b> & more\nsecond line| ) ) ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `*<w:r><w:t xml:space="preserve">&lt;b&gt;not bold&lt;/b&gt; &amp; more</w:t></w:r><w:r><w:br/></w:r>`
           && `<w:r><w:t xml:space="preserve">second line</w:t></w:r>*` ).

  ENDMETHOD.

  METHOD scalars.

    DATA(lt_table) = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->table(
                                                       VALUE string_table( ( `a` ) ( `b` ) ) )->render( ) )->tables( ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_tables( ( VALUE #( ( VALUE #( ( `a` ) ) ) ( VALUE #( ( `b` ) ) ) ) ) )
        act = lt_table ).

  ENDMETHOD.

  METHOD empty.

    DATA lt_item TYPE ty_t_item.

    " no rows, no titles: no table
    cl_abap_unit_assert=>assert_equals( exp = `<w:p/>`
                                        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( lt_item ) ) ).
    " titles: the header row alone
    cl_abap_unit_assert=>assert_equals(
        exp = 1
        act = count( val = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = lt_item
                                                                                     titles = VALUE #( ( `Item` ) ) ) )
                     sub = `<w:tr>` ) ).

  ENDMETHOD.

  METHOD titles_without_rows.

    DATA lt_deep TYPE ty_t_deep.

    " a component that is a table is no column - with rows and without them
    DATA(lt_title) = VALUE string_table( ( `Material` ) ( `Quantity` ) ).
    cl_abap_unit_assert=>assert_equals(
        exp = 2
        act = count( val = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = lt_deep
                                                                                     titles = lt_title ) )
                     sub = `<w:tc>` ) ).
    INSERT VALUE #( matnr = `A-100`
                    menge = 3 ) INTO TABLE lt_deep.
    cl_abap_unit_assert=>assert_equals(
        exp = 4
        act = count( val = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->table( data   = lt_deep
                                                                                     titles = lt_title ) )
                     sub = `<w:tc>` ) ).

  ENDMETHOD.

  METHOD no_column.

    " rows of nothing but a table have no value to show
    TRY.
        zabapdoc_cl_adoc_docx=>create( )->table( VALUE ty_t_serials( ( serials = VALUE #( ( `S1` ) ) ) ) ).
        cl_abap_unit_assert=>fail( `no exception for a table without a column` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `DOCX_CREATE*no column*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD read_back.

    DATA(lt_table) = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->table(
                                                       data   = items( )
                                                       titles = VALUE #( ( `Item` ) ( `Material` ) ) )->render( ) )->tables( ).

    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = lines( lt_table[ 1 ] ) ).
    cl_abap_unit_assert=>assert_equals( exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_row( ( `Item` ) ( `Material` ) ( `` ) ( `` ) ( `` ) )
                                        act = lt_table[ 1 ][ 1 ] ).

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

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>`
           && `<w:r><w:t xml:space="preserve">first</w:t></w:r></w:p>`
           && `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">second</w:t></w:r></w:p>`
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->list( VALUE #( ( `first` ) ( `<b>second</b>` ) ) ) ) ).

  ENDMETHOD.

  METHOD numbered_restart.

    DATA(lo_doc) = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->list( t_text   = VALUE #( ( `a` ) ( `b` ) )
                  numbered = abap_true ).
    lo_doc->list( VALUE #( ( `c` ) ) ).
    lo_doc->list( t_text   = VALUE #( ( `d` ) )
                  numbered = abap_true ).

    " a w:num per list: the numbered ones on the definition of numbers, starting at 1
    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( lo_doc->render( ) )->get_text( `word/numbering.xml` )
        exp = `*<w:num w:numId="1"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`
           && `<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>`
           && `<w:num w:numId="3"><w:abstractNumId w:val="1"/><w:lvlOverride*</w:num></w:numbering>` ).
    DATA(lv_body) = ltcl_text=>body( lo_doc ).
    LOOP AT VALUE string_table( ( `<w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">b<` )
                                ( `<w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">c<` )
                                ( `<w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t xml:space="preserve">d<` ) ) INTO DATA(lv_item).
      cl_abap_unit_assert=>assert_true( act = xsdbool( find( val = lv_body
                                                             sub = lv_item ) >= 0 )
                                        msg = lv_item ).
    ENDLOOP.

  ENDMETHOD.

  METHOD numbering_part.

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->list( VALUE #( ( `a` ) ) )->render( ) ).

    DATA(lt_part) = lo_pkg->parts( ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_numbering
                                        act = lt_part[ name = `word/numbering.xml` ]-content_type ).
    DATA(lt_rel) = lo_pkg->rels( `word/document.xml` ).
    cl_abap_unit_assert=>assert_equals( exp = `word/numbering.xml`
                                        act = lt_rel[ type = zabapdoc_cl_adoc_docx_doc=>cs_part-rel_numbering ]-part ).
    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/numbering.xml` )
                                         exp = `*<w:numFmt w:val="bullet"/><w:lvlText w:val="&##8226;"/>*` ).

  ENDMETHOD.

  METHOD no_list_no_part.

    cl_abap_unit_assert=>assert_false(
        zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->paragraph( `a` )->render( ) )->has( `word/numbering.xml` ) ).

  ENDMETHOD.

  METHOD empty.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p/>`
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->list( VALUE #( ) ) ) ).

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

    DATA(lv_body) = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( content = png( )
                                                                              width   = 30
                                                                              height  = 15 ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = `<w:p><w:r><w:drawing><wp:inline *><wp:extent cx="1080000" cy="540000"/>`
           && `<wp:docPr id="1" name="Picture 1"/>*<a:blip r:embed="rIdImage1"/>*</w:drawing></w:r></w:p>` ).

  ENDMETHOD.

  METHOD parts_and_relationships.

    DATA(lo_doc) = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->image( png( ) ).
    lo_doc->image( jpeg( ) ).
    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( lo_doc->render( ) ).

    cl_abap_unit_assert=>assert_equals( exp = png( )
                                        act = lo_pkg->get( `word/media/image1.png` ) ).
    cl_abap_unit_assert=>assert_equals( exp = jpeg( )
                                        act = lo_pkg->get( `word/media/image2.jpeg` ) ).
    DATA(lt_part) = lo_pkg->parts( ).
    cl_abap_unit_assert=>assert_equals( exp = `image/png`
                                        act = lt_part[ name = `word/media/image1.png` ]-content_type ).
    cl_abap_unit_assert=>assert_equals( exp = `image/jpeg`
                                        act = lt_part[ name = `word/media/image2.jpeg` ]-content_type ).
    DATA(lt_rel) = lo_pkg->rels( `word/document.xml` ).
    cl_abap_unit_assert=>assert_equals( exp = `word/media/image2.jpeg`
                                        act = lt_rel[ id = `rIdImage2` ]-part ).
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
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( CONV xstring( `89504E470D0A1A0A0000000D4948445200000FA0000003E8` ) ) )
        exp = `*<wp:extent cx="5760000" cy="1440000"/>*` ).
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( CONV xstring( `89504E470D0A1A0A0000000D494844520000006400000FA0` ) ) )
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
    cl_abap_unit_assert=>assert_char_cp(
        act = ltcl_text=>body( zabapdoc_cl_adoc_docx=>create( )->image( CONV xstring( `FFD8FFFFFFC0001108000800080301220002110103110100` ) ) )
        exp = `*<wp:extent cx="76200" cy="76200"/>*` ).

  ENDMETHOD.

  METHOD no_image.

    TRY.
        zabapdoc_cl_adoc_docx=>create( )->image( CONV xstring( `47494638396101000100` ) ).
        cl_abap_unit_assert=>fail( `no exception for a GIF` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*no PNG and no JPEG*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD size_out_of_range.

    " a PNG header whose width does not fit a number of 4 bytes with a sign
    TRY.
        zabapdoc_cl_adoc_docx=>create( )->image( CONV xstring( `89504E470D0A1A0A0000000D49484452FFFFFFFF00000003` ) ).
        cl_abap_unit_assert=>fail( `no exception for a width out of range` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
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

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->header( `ACME <b>GmbH</b>` )->render( ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/header1.xml` )
        exp = `*<w:hdr *><w:p><w:r><w:t xml:space="preserve">ACME </w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">GmbH</w:t></w:r></w:p></w:hdr>` ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/document.xml` )
        exp = `*<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz *` ).

  ENDMETHOD.

  METHOD footer_fields.

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->footer(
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
    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->footer(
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

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->header( `a` )->footer( `b` )->render( ) ).

    DATA(lt_part) = lo_pkg->parts( ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_header
                                        act = lt_part[ name = `word/header1.xml` ]-content_type ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_doc=>cs_part-ct_footer
                                        act = lt_part[ name = `word/footer1.xml` ]-content_type ).
    DATA(lt_rel) = lo_pkg->rels( `word/document.xml` ).
    cl_abap_unit_assert=>assert_equals( exp = `word/footer1.xml`
                                        act = lt_rel[ type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-footer ]-part ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/document.xml` )
        exp = `*<w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/>*` ).

  ENDMETHOD.

  METHOD none.

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) ).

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
    DATA(lv_template) = zabapdoc_cl_adoc_docx=>create( )->header( `Order for {NAME}, page {PAGE}` )->paragraph( `Dear {NAME},` )->render( ).
    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>fill( template = lv_template
                                                                                 data     = VALUE ty_s_data( name = `Example AG` ) ) ).

    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/header1.xml` )
                                         exp = `*>Order for Example AG, page <*<w:fldSimple w:instr=" PAGE ">*` ).
    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/document.xml` )
                                         exp = `*>Dear Example AG,<*` ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    INSERT VALUE #( name = `doc-empty`
                    docx = zabapdoc_cl_adoc_docx=>create( )->render( )
                    text = VALUE #( ( `` ) ) ) INTO TABLE result.
    " a statement per call: the downport writes a chain of calls on one line
    DATA(lo_doc) = zabapdoc_cl_adoc_docx=>create( ).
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
    DATA(lt_rows) = VALUE string_table( ).
    LOOP AT ltcl_table=>items( ) INTO DATA(ls_item).
      DATA(lv_menge) = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-menge ).
      DATA(lv_datum) = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-datum ).
      DATA(lv_price) = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_item-price ).
      INSERT |\| { ls_item-posnr } \| { ls_item-matnr } \| { lv_menge } \| { lv_datum } \| { lv_price } \|| INTO TABLE lt_rows.
    ENDLOOP.
    DATA(lo_table) = zabapdoc_cl_adoc_docx=>create( ).
    lo_table->heading( `Items` ).
    lo_table->table( data       = ltcl_table=>items( )
                     titles     = VALUE #( ( `Item` ) ( `Material` ) ( `Quantity` ) ( `Date` ) ( `Price` ) )
                     widths     = VALUE #( ( `20` ) ( `50` ) ( `30` ) ( `30` ) ( `30` ) )
                     alignments = VALUE #( ( `center` ) ) ).
    DATA(lt_text) = VALUE string_table( ( `Items` ) ( `| Item | Material | Quantity | Date | Price |` ) ).
    INSERT LINES OF lt_rows INTO TABLE lt_text.
    INSERT `` INTO TABLE lt_text.
    INSERT VALUE #( name = `doc-table`
                    docx = lo_table->render( )
                    text = lt_text ) INTO TABLE result.
    DATA(lo_list) = zabapdoc_cl_adoc_docx=>create( ).
    lo_list->paragraph( `Steps:` ).
    lo_list->list( t_text   = VALUE #( ( `Unpack` ) ( `Check the <b>quantity</b>` ) ( `Sign` ) )
                   numbered = abap_true ).
    lo_list->paragraph( `Contents:` ).
    lo_list->list( VALUE #( ( `A-100` ) ( `B-200` ) ) ).
    lo_list->list( t_text   = VALUE #( ( `Again from one` ) )
                   numbered = abap_true ).
    INSERT VALUE #( name = `doc-list`
                    docx = lo_list->render( )
                    text = VALUE #( ( `Steps:` ) ( `Unpack` ) ( `Check the quantity` ) ( `Sign` )
                                    ( `Contents:` ) ( `A-100` ) ( `B-200` ) ( `Again from one` ) ) ) INTO TABLE result.
    DATA(lo_image) = zabapdoc_cl_adoc_docx=>create( ).
    lo_image->paragraph( `A PNG of 30 x 15 mm:` ).
    lo_image->image( content = ltcl_image=>png( )
                     width   = 30
                     height  = 15 ).
    lo_image->paragraph( `A JPEG of 20 mm:` ).
    lo_image->image( content = ltcl_image=>jpeg( )
                     width   = 20 ).
    INSERT VALUE #( name = `doc-image`
                    docx = lo_image->render( )
                    text = VALUE #( ( `A PNG of 30 x 15 mm:` ) ( `` ) ( `A JPEG of 20 mm:` ) ( `` ) ) ) INTO TABLE result.
    DATA(lo_pages) = zabapdoc_cl_adoc_docx=>create( ).
    lo_pages->header( text      = `ACME GmbH - <b>Delivery note</b>`
                      alignment = `right` ).
    lo_pages->footer( text      = `<b>Page {PAGE}</b> of {PAGES}`
                      alignment = `center` ).
    lo_pages->paragraph( `First page.` ).
    lo_pages->page_break( ).
    lo_pages->paragraph( `Second page.` ).
    INSERT VALUE #( name = `doc-header-footer`
                    docx = lo_pages->render( )
                    text = VALUE #( ( `First page.` ) ( `` ) ( `Second page.` ) ) ) INTO TABLE result.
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
    DATA(doc) = zabapdoc_cl_adoc_docx=>create( ).
    doc->sections( VALUE #( ( title = `A` paragraphs = VALUE #( ( `North` ) ) rows = VALUE #( ( `Box 4` ) ) )
                            ( title = `B` paragraphs = VALUE #( ( `South` ) ) ) ) ).
    DATA(pkg) = zabapdoc_cl_adoc_docx_pkg=>load( doc->render( ) ).
    cl_abap_unit_assert=>assert_char_cp( act = pkg->get_text( `word/document.xml` )
                                         exp = `*North*<w:tbl>*<w:tc><w:tbl>*Box 4*</w:tbl><w:p/></w:tc>*South*` ).
  ENDMETHOD.
ENDCLASS.
