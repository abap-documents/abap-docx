CLASS ltcl_docx DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.
    METHODS product FOR TESTING.

ENDCLASS.


CLASS ltcl_docx IMPLEMENTATION.

  METHOD product.

    cl_abap_unit_assert=>assert_equals( exp = `abap-docx`
                                        act = zabaputil_cl_util_docx=>product ).

  ENDMETHOD.

ENDCLASS.
