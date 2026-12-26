CLASS ltcl_docx DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.
    METHODS product FOR TESTING.
    METHODS fill FOR TESTING.
    METHODS fill_strict FOR TESTING.
    METHODS fill_with_log FOR TESTING.
    METHODS read FOR TESTING.
    METHODS create FOR TESTING.

    "! A template of one paragraph
    CLASS-METHODS template
      IMPORTING
        !text         TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

ENDCLASS.


CLASS ltcl_docx IMPLEMENTATION.

  METHOD template.

    DATA lv_ct TYPE string.
    DATA lv_rels TYPE string.
    DATA lv_doc TYPE string.
    DATA temp1 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp2 LIKE LINE OF temp1.
    lv_ct = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
               && `<Default Extension="xml" ContentType="application/xml"/></Types>`.
    lv_rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    lv_doc = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
                && |<w:body><w:p><w:r><w:t>{ text }</w:t></w:r></w:p></w:body></w:document>|.
    CLEAR temp1.
    temp2-name = `[Content_Types].xml`.
    temp2-content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_ct ).
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `_rels/.rels`.
    temp2-content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_rels ).
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `word/document.xml`.
    temp2-content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_doc ).
    INSERT temp2 INTO TABLE temp1.
    result = zabapdoc_cl_adoc_docx_context=>zip_pack( temp1 ).

  ENDMETHOD.

  METHOD create.

    cl_abap_unit_assert=>assert_equals( exp = ``
                                        act = zabapdoc_cl_adoc_docx=>read( zabapdoc_cl_adoc_docx=>create( )->render( ) )->text( ) ).

  ENDMETHOD.

  METHOD read.

    cl_abap_unit_assert=>assert_equals( exp = `Dear Example AG,`
                                        act = zabapdoc_cl_adoc_docx=>read( template( `Dear Example AG,` ) )->text( ) ).

  ENDMETHOD.

  METHOD fill_with_log.

    TYPES: BEGIN OF ty_s_data,
             name TYPE string,
             text TYPE string,
           END OF ty_s_data.

    " a template made here: the facade hands it to zabapdoc_cl_adoc_docx_tpl
    DATA temp3 TYPE ty_s_data.
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp4 TYPE string_table.
    CLEAR temp3.
    temp3-name = `Example AG`.
    temp3-text = `no date`.
    lo_filled = zabapdoc_cl_adoc_docx=>fill_with_log(
                          template = template( `Dear {NAME}, {UNKNOWN} {TEXT:date} {NAME} {UNKNOWN} {CUSTOMER-NAME}` )
                          data     = temp3 ).

    CLEAR temp4.
    INSERT `{UNKNOWN}` INTO TABLE temp4.
    INSERT `{TEXT:date}` INTO TABLE temp4.
    INSERT `{CUSTOMER-NAME}` INTO TABLE temp4.
    cl_abap_unit_assert=>assert_equals( exp = temp4
                                        act = lo_filled->missing( ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( lo_filled->document( ) )->get_text( `word/document.xml` )
        exp = `*>Dear Example AG, {UNKNOWN} {TEXT:date} Example AG {UNKNOWN} {CUSTOMER-NAME}</w:t>*` ).

  ENDMETHOD.

  METHOD fill_strict.

    TYPES: BEGIN OF ty_s_data,
             name TYPE string,
           END OF ty_s_data.
    DATA temp6 TYPE ty_s_data.
    DATA ls_data LIKE temp6.
    DATA lv_docx TYPE xstring.
        DATA lx_error TYPE REF TO zabapdoc_cx_adoc_docx_error.
    CLEAR temp6.
    temp6-name = `Example AG`.
    ls_data = temp6.
    lv_docx = zabapdoc_cl_adoc_docx=>fill_strict( template = template( `Dear {NAME}` )
                                                        data     = ls_data ).
    cl_abap_unit_assert=>assert_not_initial( lv_docx ).
    TRY.
        zabapdoc_cl_adoc_docx=>fill_strict( template = template( `{NAME} {UNKNOWN}` )
                                            data     = ls_data ).
        cl_abap_unit_assert=>fail( ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx_error.
        cl_abap_unit_assert=>assert_char_cp( act = lx_error->get_text( )
                                             exp = `*{UNKNOWN}*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD fill.

    DATA lv_template TYPE xstring.
TYPES BEGIN OF ty_s_data.
TYPES name TYPE string.
TYPES END OF ty_s_data.
    DATA temp7 TYPE ty_s_data.
    DATA lv_docx TYPE xstring.
    lv_template = template( `Dear {NAME},` ).

    CLEAR temp7.
    temp7-name = `Example AG`.
    lv_docx = zabapdoc_cl_adoc_docx=>fill( template = lv_template
                                                 data     = temp7 ).

    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( lv_docx )->get_text( `word/document.xml` )
        exp = `*<w:t xml:space="preserve">Dear Example AG,</w:t>*` ).

  ENDMETHOD.

  METHOD product.

    cl_abap_unit_assert=>assert_equals( exp = `abap-docx`
                                        act = zabapdoc_cl_adoc_docx=>product ).

  ENDMETHOD.

ENDCLASS.
