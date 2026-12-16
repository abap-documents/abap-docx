"! The documents of the sample, for the reference tools of the workflow
"! docx_validate (.github/scripts/docx-validate.mjs)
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

    "! The text of the filled delivery note, a line per paragraph or row
    CLASS-METHODS expected
      RETURNING
        VALUE(result) TYPE string_table.

  PRIVATE SECTION.

    METHODS every_document_reads FOR TESTING.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD expected.

    DATA(ls_data) = zabaputil_cl_util_docx_demo=>data( ).
    result = VALUE #( ( |{ ls_data-customer-name }\\n{ ls_data-customer-street }\\n{ ls_data-customer-city }| )
                      ( |Example Town, { zabaputil_cl_util_docx_context=>conv_get_text_by_user( ls_data-date ) }| )
                      ( |Delivery note { ls_data-number }| )
                      ( `Dear customer,` )
                      ( `we deliver the following items:` )
                      ( `| Item | Material | Quantity | Amount |` ) ).
    LOOP AT ls_data-t_items INTO DATA(ls_item).
      DATA(lv_quantity) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val  = ls_item-menge
                                                                               unit = ls_item-meins ).
      DATA(lv_amount) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = ls_item-netwr
                                                                             currency = ls_item-waers ).
      INSERT |\| { ls_item-posnr } \| { ls_item-matnr } \| { lv_quantity } { ls_item-meins } \| { lv_amount } { ls_item-waers } \||
             INTO TABLE result.
    ENDLOOP.
    INSERT LINES OF VALUE string_table( ( |Note: { ls_data-note }| ) ( `Kind regards` ) ( `ACME GmbH` ) ) INTO TABLE result.

  ENDMETHOD.

  METHOD documents.

    INSERT VALUE #( name = `demo-template`
                    docx = zabaputil_cl_util_docx_demo=>template( ) ) INTO TABLE result.
    INSERT VALUE #( name = `demo-document`
                    docx = zabaputil_cl_util_docx_demo=>document( )
                    text = expected( ) ) INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_reads.

    LOOP AT documents( ) INTO DATA(ls_document).
      cl_abap_unit_assert=>assert_not_initial( act = zabaputil_cl_util_docx=>read( ls_document-docx )->paragraphs( )
                                               msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_demo DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    METHODS template_asks FOR TESTING.
    METHODS data_has_all FOR TESTING.
    METHODS document_text FOR TESTING.
    METHODS document_table FOR TESTING.
    METHODS footer_filled FOR TESTING.

ENDCLASS.


CLASS ltcl_demo IMPLEMENTATION.

  METHOD template_asks.

    DATA(lt_placeholder) = zabaputil_cl_util_docx=>read( zabaputil_cl_util_docx_demo=>template( ) )->placeholders( ).

    cl_abap_unit_assert=>assert_true( xsdbool( line_exists( lt_placeholder[ name = `T_ITEMS` kind = `repeat` ] ) ) ).
    cl_abap_unit_assert=>assert_true( xsdbool( line_exists( lt_placeholder[ name   = `NETWR`
                                                                          format = `amount:WAERS`
                                                                          table  = `T_ITEMS` ] ) ) ).
    cl_abap_unit_assert=>assert_true( xsdbool( line_exists( lt_placeholder[ name = `NOTE` kind = `condition` ] ) ) ).
    cl_abap_unit_assert=>assert_true( xsdbool( line_exists( lt_placeholder[ name = `CUSTOMER-CITY` ] ) ) ).

  ENDMETHOD.

  METHOD data_has_all.

    " every placeholder of the template gets its value
    cl_abap_unit_assert=>assert_initial( zabaputil_cl_util_docx=>fill_with_log( template = zabaputil_cl_util_docx_demo=>template( )
                                                                                data     = zabaputil_cl_util_docx_demo=>data( ) )->missing( ) ).

  ENDMETHOD.

  METHOD document_text.

    DATA(lt_paragraph) = zabaputil_cl_util_docx=>read( zabaputil_cl_util_docx_demo=>document( ) )->paragraphs( ).
    DATA(lt_expected) = ltcl_output=>expected( ).

    cl_abap_unit_assert=>assert_equals( exp = replace( val  = lt_expected[ 1 ]
                                                       sub  = `\n`
                                                       with = |\n|
                                                       occ  = 0 )
                                        act = lt_paragraph[ 1 ]-text ).
    cl_abap_unit_assert=>assert_equals( exp = `Title`
                                        act = lt_paragraph[ 3 ]-style ).
    cl_abap_unit_assert=>assert_equals( exp = `Delivery note DN-2027-0042`
                                        act = lt_paragraph[ 3 ]-text ).
    cl_abap_unit_assert=>assert_equals( exp = `Note: Please deliver to the gate on the north side.`
                                        act = lt_paragraph[ 6 ]-text ).

  ENDMETHOD.

  METHOD document_table.

    DATA(lt_table) = zabaputil_cl_util_docx=>read( zabaputil_cl_util_docx_demo=>document( ) )->tables( ).

    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = lines( lt_table ) ).
    DATA(lt_rows) = lt_table[ 1 ].
    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = lines( lt_rows ) ).
    DATA(lt_cells) = lt_rows[ 3 ].
    cl_abap_unit_assert=>assert_equals( exp = `B-200 Cable, 5 m`
                                        act = lt_cells[ 2 ] ).

  ENDMETHOD.

  METHOD footer_filled.

    cl_abap_unit_assert=>assert_char_cp(
        act = zabaputil_cl_util_docx_pkg=>load( zabaputil_cl_util_docx_demo=>document( ) )->get_text( `word/footer1.xml` )
        exp = `*>Delivery note DN-2027-0042 - page <*` ).

  ENDMETHOD.

ENDCLASS.
