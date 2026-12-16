CLASS ltcl_docx DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.
    METHODS product FOR TESTING.
    METHODS fill FOR TESTING.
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

    DATA(lv_ct) = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
               && `<Default Extension="xml" ContentType="application/xml"/></Types>`.
    DATA(lv_rels) = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    DATA(lv_doc) = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
                && |<w:body><w:p><w:r><w:t>{ text }</w:t></w:r></w:p></w:body></w:document>|.
    result = zabaputil_cl_util_docx_context=>zip_pack( VALUE #(
        ( name = `[Content_Types].xml` content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_ct ) )
        ( name = `_rels/.rels`         content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_rels ) )
        ( name = `word/document.xml`   content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_doc ) ) ) ).

  ENDMETHOD.

  METHOD create.

    cl_abap_unit_assert=>assert_equals( exp = ``
                                        act = zabaputil_cl_util_docx=>read( zabaputil_cl_util_docx=>create( )->render( ) )->text( ) ).

  ENDMETHOD.

  METHOD read.

    cl_abap_unit_assert=>assert_equals( exp = `Dear Example AG,`
                                        act = zabaputil_cl_util_docx=>read( template( `Dear Example AG,` ) )->text( ) ).

  ENDMETHOD.

  METHOD fill_with_log.

    TYPES: BEGIN OF ty_s_data,
             name TYPE string,
             text TYPE string,
           END OF ty_s_data.

    " a template made here: the facade hands it to zabaputil_cl_util_docx_tpl
    DATA(lo_filled) = zabaputil_cl_util_docx=>fill_with_log(
                          template = template( `Dear {NAME}, {UNKNOWN} {TEXT:date} {NAME} {UNKNOWN} {CUSTOMER-NAME}` )
                          data     = VALUE ty_s_data( name = `Example AG`
                                                      text = `no date` ) ).

    cl_abap_unit_assert=>assert_equals( exp = VALUE string_table( ( `{UNKNOWN}` ) ( `{TEXT:date}` ) ( `{CUSTOMER-NAME}` ) )
                                        act = lo_filled->missing( ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = zabaputil_cl_util_docx_pkg=>load( lo_filled->document( ) )->get_text( `word/document.xml` )
        exp = `*>Dear Example AG, {UNKNOWN} {TEXT:date} Example AG {UNKNOWN} {CUSTOMER-NAME}</w:t>*` ).

  ENDMETHOD.

  METHOD fill.

    DATA(lv_template) = template( `Dear {NAME},` ).
    TYPES: BEGIN OF ty_s_data,
             name TYPE string,
           END OF ty_s_data.

    DATA(lv_docx) = zabaputil_cl_util_docx=>fill( template = lv_template
                                                  data     = VALUE ty_s_data( name = `Example AG` ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = zabaputil_cl_util_docx_pkg=>load( lv_docx )->get_text( `word/document.xml` )
        exp = `*<w:t xml:space="preserve">Dear Example AG,</w:t>*` ).

  ENDMETHOD.

  METHOD product.

    cl_abap_unit_assert=>assert_equals( exp = `abap-docx`
                                        act = zabaputil_cl_util_docx=>product ).

  ENDMETHOD.

ENDCLASS.
