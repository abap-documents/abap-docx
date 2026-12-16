CLASS ltcl_docx DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.
    METHODS product FOR TESTING.
    METHODS fill FOR TESTING.

ENDCLASS.


CLASS ltcl_docx IMPLEMENTATION.

  METHOD fill.

    " a template made here: the facade hands it to zabaputil_cl_util_docx_tpl
    DATA(lv_ct) = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
               && `<Default Extension="xml" ContentType="application/xml"/></Types>`.
    DATA(lv_rels) = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    DATA(lv_doc) = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
                && `<w:body><w:p><w:r><w:t>Dear {NAME},</w:t></w:r></w:p></w:body></w:document>`.
    DATA(lv_template) = zabaputil_cl_util_docx_context=>zip_pack( VALUE #(
        ( name = `[Content_Types].xml` content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_ct ) )
        ( name = `_rels/.rels`         content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_rels ) )
        ( name = `word/document.xml`   content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_doc ) ) ) ).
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
