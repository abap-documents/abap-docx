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
      ty_t_document TYPE STANDARD TABLE OF ty_s_document WITH DEFAULT KEY.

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

    DATA ls_data TYPE zabapdoc_cl_adoc_docx_demo=>ty_s_delivery.
    DATA temp1 TYPE string_table.
    DATA temp2 LIKE LINE OF temp1.
    DATA temp5 LIKE LINE OF temp1.
    DATA temp6 LIKE LINE OF temp1.
    DATA ls_item LIKE LINE OF ls_data-t_items.
      DATA lv_quantity TYPE string.
      DATA lv_amount TYPE string.
      DATA temp3 LIKE LINE OF result.
    DATA temp4 TYPE string_table.
    DATA temp7 LIKE LINE OF temp4.
    ls_data = zabapdoc_cl_adoc_docx_demo=>data( ).
    CLEAR temp1.
    temp2 = |{ ls_data-customer-name }\\n{ ls_data-customer-street }\\n{ ls_data-customer-city }|.
    INSERT temp2 INTO TABLE temp1.
    temp5 = |Example Town, { zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_data-date ) }|.
    INSERT temp5 INTO TABLE temp1.
    temp6 = |Delivery note { ls_data-number }|.
    INSERT temp6 INTO TABLE temp1.
    INSERT `Dear customer,` INTO TABLE temp1.
    INSERT `we deliver the following items:` INTO TABLE temp1.
    INSERT `| Item | Material | Quantity | Amount |` INTO TABLE temp1.
    result = temp1.
    LOOP AT ls_data-t_items INTO ls_item.
      lv_quantity = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val  = ls_item-menge
                                                                                unit = ls_item-meins ).
      lv_amount = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = ls_item-netwr
                                                                              currency = ls_item-waers ).
      temp3 = |\| { ls_item-posnr } \| { ls_item-matnr } \| { lv_quantity } { ls_item-meins } \| { lv_amount } { ls_item-waers } \||.
      INSERT temp3
             INTO TABLE result.
    ENDLOOP.
    CLEAR temp4.
    temp7 = |Note: { ls_data-note }|.
    INSERT temp7 INTO TABLE temp4.
    INSERT `Kind regards` INTO TABLE temp4.
    INSERT `ACME GmbH` INTO TABLE temp4.
    INSERT LINES OF temp4 INTO TABLE result.

  ENDMETHOD.

  METHOD documents.

    DATA temp6 TYPE ltcl_output=>ty_s_document.
    DATA temp7 TYPE ltcl_output=>ty_s_document.
    CLEAR temp6.
    temp6-name = `demo-template`.
    temp6-docx = zabapdoc_cl_adoc_docx_demo=>template( ).
    INSERT temp6 INTO TABLE result.
    CLEAR temp7.
    temp7-name = `demo-document`.
    temp7-docx = zabapdoc_cl_adoc_docx_demo=>document( ).
    temp7-text = expected( ).
    INSERT temp7 INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_reads.

    DATA temp8 TYPE ltcl_output=>ty_t_document.
    DATA ls_document LIKE LINE OF temp8.
    temp8 = documents( ).
    LOOP AT temp8 INTO ls_document.
      cl_abap_unit_assert=>assert_not_initial( act = zabapdoc_cl_adoc_docx=>read( ls_document-docx )->paragraphs( )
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

    DATA lt_placeholder TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_placeholder.
    DATA temp1 TYPE xsdboolean.
    DATA temp5 LIKE sy-subrc.
    DATA temp2 TYPE xsdboolean.
    DATA temp6 LIKE sy-subrc.
    DATA temp3 TYPE xsdboolean.
    DATA temp7 LIKE sy-subrc.
    DATA temp4 TYPE xsdboolean.
    DATA temp8 LIKE sy-subrc.
    lt_placeholder = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx_demo=>template( ) )->placeholders( ).

    READ TABLE lt_placeholder WITH KEY name = `T_ITEMS` kind = `repeat` TRANSPORTING NO FIELDS.
    temp5 = sy-subrc.
    temp1 = boolc( temp5 = 0 ).
    cl_abap_unit_assert=>assert_true( temp1 ).
    READ TABLE lt_placeholder WITH KEY name = `NETWR` format = `amount:WAERS` table = `T_ITEMS` TRANSPORTING NO FIELDS.
    temp6 = sy-subrc.
    temp2 = boolc( temp6 = 0 ).
    cl_abap_unit_assert=>assert_true( temp2 ).
    READ TABLE lt_placeholder WITH KEY name = `NOTE` kind = `condition` TRANSPORTING NO FIELDS.
    temp7 = sy-subrc.
    temp3 = boolc( temp7 = 0 ).
    cl_abap_unit_assert=>assert_true( temp3 ).
    READ TABLE lt_placeholder WITH KEY name = `CUSTOMER-CITY` TRANSPORTING NO FIELDS.
    temp8 = sy-subrc.
    temp4 = boolc( temp8 = 0 ).
    cl_abap_unit_assert=>assert_true( temp4 ).

  ENDMETHOD.

  METHOD data_has_all.

    " every placeholder of the template gets its value
    cl_abap_unit_assert=>assert_initial( zabapdoc_cl_adoc_docx=>fill_with_log( template = zabapdoc_cl_adoc_docx_demo=>template( )
                                                                               data     = zabapdoc_cl_adoc_docx_demo=>data( ) )->missing( ) ).

  ENDMETHOD.

  METHOD document_text.

    DATA lt_paragraph TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph.
    DATA lt_expected TYPE string_table.
    FIELD-SYMBOLS <temp9> LIKE LINE OF lt_expected.
    DATA temp10 LIKE sy-tabix.
    FIELD-SYMBOLS <temp8> LIKE LINE OF lt_paragraph.
    DATA temp9 LIKE sy-tabix.
    FIELD-SYMBOLS <temp11> LIKE LINE OF lt_paragraph.
    DATA temp12 LIKE sy-tabix.
    FIELD-SYMBOLS <temp13> LIKE LINE OF lt_paragraph.
    DATA temp14 LIKE sy-tabix.
    FIELD-SYMBOLS <temp15> LIKE LINE OF lt_paragraph.
    DATA temp16 LIKE sy-tabix.
    lt_paragraph = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx_demo=>document( ) )->paragraphs( ).
    lt_expected = ltcl_output=>expected( ).

    temp10 = sy-tabix.
    READ TABLE lt_expected INDEX 1 ASSIGNING <temp9>.
    sy-tabix = temp10.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    temp9 = sy-tabix.
    READ TABLE lt_paragraph INDEX 1 ASSIGNING <temp8>.
    sy-tabix = temp9.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = replace( val  = <temp9>
                                                       sub  = `\n`
                                                       with = |\n|
                                                       occ  = 0 )
                                        act = <temp8>-text ).
    temp12 = sy-tabix.
    READ TABLE lt_paragraph INDEX 3 ASSIGNING <temp11>.
    sy-tabix = temp12.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `Title`
                                        act = <temp11>-style ).
    temp14 = sy-tabix.
    READ TABLE lt_paragraph INDEX 3 ASSIGNING <temp13>.
    sy-tabix = temp14.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `Delivery note DN-2027-0042`
                                        act = <temp13>-text ).
    temp16 = sy-tabix.
    READ TABLE lt_paragraph INDEX 6 ASSIGNING <temp15>.
    sy-tabix = temp16.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `Note: Please deliver to the gate on the north side.`
                                        act = <temp15>-text ).

  ENDMETHOD.

  METHOD document_table.

    DATA lt_table TYPE zabapdoc_cl_adoc_docx_reader=>ty_t_tables.
    DATA lt_rows LIKE LINE OF lt_table.
    FIELD-SYMBOLS <temp10> LIKE LINE OF lt_table.
    DATA temp11 LIKE sy-tabix.
    DATA lt_cells LIKE LINE OF lt_rows.
    FIELD-SYMBOLS <temp12> LIKE LINE OF lt_rows.
    DATA temp13 LIKE sy-tabix.
    FIELD-SYMBOLS <temp17> LIKE LINE OF lt_cells.
    DATA temp18 LIKE sy-tabix.
    lt_table = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx_demo=>document( ) )->tables( ).

    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = lines( lt_table ) ).
    temp11 = sy-tabix.
    READ TABLE lt_table INDEX 1 ASSIGNING <temp10>.
    sy-tabix = temp11.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    lt_rows = <temp10>.
    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = lines( lt_rows ) ).
    temp13 = sy-tabix.
    READ TABLE lt_rows INDEX 3 ASSIGNING <temp12>.
    sy-tabix = temp13.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    lt_cells = <temp12>.
    temp18 = sy-tabix.
    READ TABLE lt_cells INDEX 2 ASSIGNING <temp17>.
    sy-tabix = temp18.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `B-200 Cable, 5 m`
                                        act = <temp17> ).

  ENDMETHOD.

  METHOD footer_filled.

    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx_demo=>document( ) )->get_text( `word/footer1.xml` )
        exp = `*>Delivery note DN-2027-0042 - page <*` ).

  ENDMETHOD.

ENDCLASS.
