"! The documents of test/, as npm run test-files writes them into this class
CLASS ltcl_files DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! A document of test/ (written by hand, zipped by the script)
    CLASS-METHODS docx
      IMPORTING
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

    "! The names of the documents of test/word/ (saved by Word) - none until they are there
    CLASS-METHODS word_names
      RETURNING
        VALUE(result) TYPE string_table.

    "! A document of test/word/
    CLASS-METHODS word
      IMPORTING
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

  PRIVATE SECTION.

    CLASS-METHODS docx_base64
      IMPORTING
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS word_base64
      IMPORTING
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

ENDCLASS.


CLASS ltcl_files IMPLEMENTATION.

  METHOD docx.

    DATA(lv_base64) = docx_base64( name ).
    cl_abap_unit_assert=>assert_not_initial( act = lv_base64
                                             msg = |no document { name } in test/| ).
    result = zabaputil_cl_util_docx_context=>conv_decode_x_base64( lv_base64 ).

  ENDMETHOD.

  METHOD word_names.

    DATA(lv_names) = word_base64( `*` ).
    IF lv_names IS NOT INITIAL.
      SPLIT lv_names AT ` ` INTO TABLE result.
    ENDIF.

  ENDMETHOD.

  METHOD word.

    result = zabaputil_cl_util_docx_context=>conv_decode_x_base64( word_base64( name ) ).

  ENDMETHOD.

  METHOD docx_base64.

    " BEGIN GENERATED files=docx - npm run test-files writes this from test/*.docx
    CASE name.
      WHEN `*`.
        result = `placeholder split table-row`.
      WHEN `placeholder`.
        result = `UEsDBBQAAAgIAAAAIQDIZt/Q7wAAAK8BAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbH2QvU7DMBSF9z6F5RXFDgwIoTod+BmBoTyAZd8kVu17LV83pG+P0pYO`.
        result = result && `qDCfn+/orDdzimKCwoHQyFvVSgHoyAccjPzcvjYPUnC16G0kBCMPwHLTrdbbQwYWc4rIRo615ket2Y2QLCvKgHOKPZVkKysqg87W7ewA+q5t77UjrIC1qUuH`.
        result = result && `7NbP0Nt9rOJlroCnIQUiS/F0Mi4sI23OMThbA6Ge0P+iNGeCKhCPHh5D5ps5RamvEhblb8A59z5BKcGD+LClvtkERuovKl57cvsEWNX/NVd2Ut8HB5f80pYL`.
        result = result && `OWAOOKSoLkqyAX/26+Pd3eobUEsDBBQAAAgIAAAAIQA6SRuAtAAAACsBAAALAAAAX3JlbHMvLnJlbHONz7GOwjAQBNCer7C2vzhQIITi0CAk2lP4AMveJBb2`.
        result = result && `ruX1HeHvaSgAXXHtaPRG0x2WFNUvFglMBtZNCwrJsQ80GbgMp68dKKmWvI1MaOCOAod+1X1jtDUwyRyyqCVFEgNzrXmvtbgZk5WGM9KS4sgl2SoNl0ln6652`.
        result = result && `Qr1p260urwb0b6Y6ewPl7NeghnvG/9g8jsHhkd1PQqp/THw0QA22TFgN3Lh47Z9xs6QIuu/028V+9QBQSwMEFAAACAgAAAAhAN6CxvojAQAAywEAABEAAAB3`.
        result = result && `b3JkL2RvY3VtZW50LnhtbG2R3UoDMRCF732KkGvd7NrS1rDZIqh3FcH6AOnu7A9uMmGSNq3iu0tWpEW8OcNHzpyZJOX6aEZ2APIDWsWLLOcMbI3NYDvF37ZP`.
        result = result && `NyvOfNC20SNaUPwEnq+rqzLKBuu9ARvY0YzWy6h4H4KTQvi6B6N9hg7s0YwtktHBZ0idiEiNI6zB+8F2ZhS3eb4QRg+WV2WUO2xOqboklGRKl97pGhR3BB7o`.
        result = result && `ALx6AE3s8/l+8/h1XYooQ5WUJnV/Eqptr+07O+GetUipEkNqgLJ/Oz3U4WXqdN3rB4vpYkVxly84i7JXvFisZisufgwbTSzKgE7xYl4sk4WGrg9n3GEIaFLE`.
        result = result && `bJ54hPbitAfdACm+zFcJW8Rwgd0+TJinceK8mvh9KXH+herqG1BLAQIUABQAAAgIAAAAIQDIZt/Q7wAAAK8BAAATAAAAAAAAAAAAAAAAAAAAAABbQ29udGVu`.
        result = result && `dF9UeXBlc10ueG1sUEsBAhQAFAAACAgAAAAhADpJG4C0AAAAKwEAAAsAAAAAAAAAAAAAAAAAIAEAAF9yZWxzLy5yZWxzUEsBAhQAFAAACAgAAAAhAN6Cxvoj`.
        result = result && `AQAAywEAABEAAAAAAAAAAAAAAAAA/QEAAHdvcmQvZG9jdW1lbnQueG1sUEsFBgAAAAADAAMAuQAAAE8DAAAAAA==`.
      WHEN `split`.
        result = `UEsDBBQAAAgIAAAAIQDIZt/Q7wAAAK8BAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbH2QvU7DMBSF9z6F5RXFDgwIoTod+BmBoTyAZd8kVu17LV83pG+P0pYO`.
        result = result && `qDCfn+/orDdzimKCwoHQyFvVSgHoyAccjPzcvjYPUnC16G0kBCMPwHLTrdbbQwYWc4rIRo615ket2Y2QLCvKgHOKPZVkKysqg87W7ewA+q5t77UjrIC1qUuH`.
        result = result && `7NbP0Nt9rOJlroCnIQUiS/F0Mi4sI23OMThbA6Ge0P+iNGeCKhCPHh5D5ps5RamvEhblb8A59z5BKcGD+LClvtkERuovKl57cvsEWNX/NVd2Ut8HB5f80pYL`.
        result = result && `OWAOOKSoLkqyAX/26+Pd3eobUEsDBBQAAAgIAAAAIQA6SRuAtAAAACsBAAALAAAAX3JlbHMvLnJlbHONz7GOwjAQBNCer7C2vzhQIITi0CAk2lP4AMveJBb2`.
        result = result && `ruX1HeHvaSgAXXHtaPRG0x2WFNUvFglMBtZNCwrJsQ80GbgMp68dKKmWvI1MaOCOAod+1X1jtDUwyRyyqCVFEgNzrXmvtbgZk5WGM9KS4sgl2SoNl0ln6652`.
        result = result && `Qr1p260urwb0b6Y6ewPl7NeghnvG/9g8jsHhkd1PQqp/THw0QA22TFgN3Lh47Z9xs6QIuu/028V+9QBQSwMEFAAACAgAAAAhANl9GYBrAQAA2QIAABEAAAB3`.
        result = result && `b3JkL2RvY3VtZW50LnhtbI1Sy24bMQy85ysEnRtrtwkcV7A2CBDnliJA0g+QV9wHKokCJVt2g/x7obXzbArkQmJAaoYacnm5c5ZtgeKIXvF6VnEGvkUz+l7x`.
        result = result && `Xw83pwvOYtLeaIseFN9D5JfNyTJLg+3GgU9s56yPMis+pBSkELEdwOk4wwB+52yH5HSKM6ReZCQTCFuIcfS9s+J7Vc2F06PnzTLLNZp9yaEEmsLdlNaiWYoX`.
        result = result && `NEnKGHQLigeCCLQF3lyDJvZY+tKhe6IixG5FxLJM+wCKxwDW3idNiYvPZLK02vcsy622ihs4vV7x9+rNz6sviay8+Z+Ex7vy5APv7erp2ztmcbTiHz/Gr/jx`.
        result = result && `MGj/m+1xwz6Me5TrkEqVGJIBmn2qHKFNB5HQ3/9huay5rn9Uc86yHBSv54uzxeGXob/VkwMYFK/P64vSQmM/pFe4xpTQFYqz84ItdG+qA2gDpPhFtSiwQ0xv`.
        result = result && `YL9JE6yO63geTTzfjXi9yebkL1BLAQIUABQAAAgIAAAAIQDIZt/Q7wAAAK8BAAATAAAAAAAAAAAAAAAAAAAAAABbQ29udGVudF9UeXBlc10ueG1sUEsBAhQA`.
        result = result && `FAAACAgAAAAhADpJG4C0AAAAKwEAAAsAAAAAAAAAAAAAAAAAIAEAAF9yZWxzLy5yZWxzUEsBAhQAFAAACAgAAAAhANl9GYBrAQAA2QIAABEAAAAAAAAAAAAA`.
        result = result && `AAAA/QEAAHdvcmQvZG9jdW1lbnQueG1sUEsFBgAAAAADAAMAuQAAAJcDAAAAAA==`.
      WHEN `table-row`.
        result = `UEsDBBQAAAgIAAAAIQDIZt/Q7wAAAK8BAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbH2QvU7DMBSF9z6F5RXFDgwIoTod+BmBoTyAZd8kVu17LV83pG+P0pYO`.
        result = result && `qDCfn+/orDdzimKCwoHQyFvVSgHoyAccjPzcvjYPUnC16G0kBCMPwHLTrdbbQwYWc4rIRo615ket2Y2QLCvKgHOKPZVkKysqg87W7ewA+q5t77UjrIC1qUuH`.
        result = result && `7NbP0Nt9rOJlroCnIQUiS/F0Mi4sI23OMThbA6Ge0P+iNGeCKhCPHh5D5ps5RamvEhblb8A59z5BKcGD+LClvtkERuovKl57cvsEWNX/NVd2Ut8HB5f80pYL`.
        result = result && `OWAOOKSoLkqyAX/26+Pd3eobUEsDBBQAAAgIAAAAIQA6SRuAtAAAACsBAAALAAAAX3JlbHMvLnJlbHONz7GOwjAQBNCer7C2vzhQIITi0CAk2lP4AMveJBb2`.
        result = result && `ruX1HeHvaSgAXXHtaPRG0x2WFNUvFglMBtZNCwrJsQ80GbgMp68dKKmWvI1MaOCOAod+1X1jtDUwyRyyqCVFEgNzrXmvtbgZk5WGM9KS4sgl2SoNl0ln6652`.
        result = result && `Qr1p260urwb0b6Y6ewPl7NeghnvG/9g8jsHhkd1PQqp/THw0QA22TFgN3Lh47Z9xs6QIuu/028V+9QBQSwMEFAAACAgAAAAhAAcGdcqoAQAA4AQAABEAAAB3`.
        result = result && `b3JkL2RvY3VtZW50LnhtbL1UTW/bMAy991cI2nmR3RRpasQp2s7LenDWLSl6HBRLsQXow5CYOp6R/z4odhoPyDAMbXeh9CSS75EQNbneKomeuXXC6BiHgwAj`.
        result = result && `rjPDhM5j/Lj8/HGMkQOqGZVG8xjX3OHr6dmkipjJNoprQFsltYuqGBcAZUSIywquqBuYkuutkmtjFQU3MDYnlbGstCbjzgmdK0nOg2BEFBUaTydVtDKs9mvp`.
        result = result && `jfUGpp+4FM/c1kgb4KiZP6a3yffdhPg7b+3e7iNgJbvlwXabJ1R5ZVdBEGBURVCXPMZsSzHZh/VdZ1Ywv82tYHdGtoFDH0j+9Zj8lhBahqy1HV/21As5paxz`.
        result = result && `7LfiHrg6UTg5Jn81RUqBW0HlO9N821ANAuo/05CXvr1V95oPyx/3yyRd7JqHr4v5yTf0ljU26c3yf7Ak81mya8ihuL+2lLwMSj/PzV2aoJlafTk5WY5n0HHn`.
        result = result && `i5+tyjC8CkZeZhHjcDQejtuBKPOUWi/elDEOL8JL72JFXsARrgyAUT7F8MJjyde924JTxm2ML4Oxh2tjoAfzDezhYdAO0sjh+yDHr2l69gtQSwECFAAUAAAI`.
        result = result && `CAAAACEAyGbf0O8AAACvAQAAEwAAAAAAAAAAAAAAAAAAAAAAW0NvbnRlbnRfVHlwZXNdLnhtbFBLAQIUABQAAAgIAAAAIQA6SRuAtAAAACsBAAALAAAAAAAA`.
        result = result && `AAAAAAAAACABAABfcmVscy8ucmVsc1BLAQIUABQAAAgIAAAAIQAHBnXKqAEAAOAEAAARAAAAAAAAAAAAAAAAAP0BAAB3b3JkL2RvY3VtZW50LnhtbFBLBQYA`.
        result = result && `AAAAAwADALkAAADUAwAAAAA=`.
    ENDCASE.
    " END GENERATED

  ENDMETHOD.

  METHOD word_base64.

    " BEGIN GENERATED files=word - npm run test-files writes this from test/word/*.docx
    CASE name.
      WHEN `*`.
        result = ``.
    ENDCASE.
    " END GENERATED

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_join DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    CONSTANTS c_ns TYPE string VALUE `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`.

    "! The document.xml of a test file
    CLASS-METHODS document
      IMPORTING
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A body of the given paragraphs, as a document of WordprocessingML
    CLASS-METHODS body
      IMPORTING
        !val          TYPE string
      RETURNING
        VALUE(result) TYPE string.

    METHODS split_found_as_one FOR TESTING.
    METHODS untouched_byte_for_byte FOR TESTING.
    METHODS rest_stays_in_last_run FOR TESTING.
    METHODS two_placeholders FOR TESTING.
    METHODS not_across_a_tab FOR TESTING.
    METHODS not_across_parents FOR TESTING.
    METHODS not_a_placeholder FOR TESTING.
    METHODS other_prefix FOR TESTING.
    METHODS placeholder_syntax FOR TESTING.

ENDCLASS.


CLASS ltcl_join IMPLEMENTATION.

  METHOD document.

    result = zabaputil_cl_util_docx_pkg=>load( ltcl_files=>docx( name ) )->get_text( `word/document.xml` ).

  ENDMETHOD.

  METHOD body.

    result = |<w:document { c_ns }><w:body>{ val }</w:body></w:document>|.

  ENDMETHOD.

  METHOD split_found_as_one.

    DATA(lv_xml) = document( `split` ).

    DATA(lv_joined) = zabaputil_cl_util_docx_tpl=>join( lv_xml ).

    " the placeholder in the first run, with its formatting; the comma stays in
    " the last one; the proofing marks between the pieces went
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Dear {NAME}</w:t></w:r>`
           && `<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t xml:space="preserve">,</w:t></w:r></w:p>`
        act = substring_before( val = substring_after( val = lv_joined
                                                       sub = `<w:body>` )
                                sub = `<w:p><w:r><w:rPr><w:i/>` ) ).
    " the paragraph without a placeholder: byte for byte, and so all behind it
    DATA(lv_second) = `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Thank you </w:t></w:r>`.
    cl_abap_unit_assert=>assert_equals( exp = substring_after( val = lv_xml
                                                               sub = lv_second )
                                        act = substring_after( val = lv_joined
                                                               sub = lv_second ) ).
    cl_abap_unit_assert=>assert_equals( exp = substring_before( val = lv_xml
                                                                sub = `<w:body>` )
                                        act = substring_before( val = lv_joined
                                                                sub = `<w:body>` ) ).

  ENDMETHOD.

  METHOD untouched_byte_for_byte.

    LOOP AT VALUE string_table( ( `placeholder` ) ( `table-row` ) ) INTO DATA(lv_name).
      DATA(lv_xml) = document( lv_name ).
      cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                          act = zabaputil_cl_util_docx_tpl=>join( lv_xml )
                                          msg = lv_name ).
    ENDLOOP.

  ENDMETHOD.

  METHOD rest_stays_in_last_run.

    DATA(lv_xml) = body( `<w:p><w:r w:rsidR="00A1"><w:t>{CUS</w:t></w:r><w:r><w:t>TOMER-</w:t></w:r>`
                      && `<w:r><w:rPr><w:i/></w:rPr><w:lastRenderedPageBreak/><w:t>NAME} and more</w:t></w:r></w:p>` ).

    cl_abap_unit_assert=>assert_equals(
        exp = body( `<w:p><w:r w:rsidR="00A1"><w:t xml:space="preserve">{CUSTOMER-NAME}</w:t></w:r>`
                 && `<w:r><w:rPr><w:i/></w:rPr><w:lastRenderedPageBreak/><w:t xml:space="preserve"> and more</w:t></w:r></w:p>` )
        act = zabaputil_cl_util_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD two_placeholders.

    DATA(lv_xml) = body( `<w:p><w:r><w:t>{A</w:t></w:r><w:r><w:t>} {</w:t></w:r><w:proofErr w:type="spellStart"/>`
                      && `<w:r><w:t>B}</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>` ).

    cl_abap_unit_assert=>assert_equals(
        exp = body( `<w:p><w:r><w:t xml:space="preserve">{A}</w:t></w:r><w:r><w:t xml:space="preserve"> {B}</w:t></w:r>`
                 && `<w:proofErr w:type="spellEnd"/></w:p>` )
        act = zabaputil_cl_util_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD not_across_a_tab.

    DATA(lv_xml) = body( `<w:p><w:r><w:t>{NA</w:t></w:r><w:r><w:tab/><w:t>ME}</w:t></w:r></w:p>`
                      && `<w:p><w:r><w:t>{NA</w:t></w:r><w:bookmarkStart w:id="0" w:name="b"/><w:r><w:t>ME}</w:t></w:r></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                        act = zabaputil_cl_util_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD not_across_parents.

    DATA(lv_xml) = body( `<w:p><w:r><w:t>{NA</w:t></w:r><w:hyperlink r:id="rId1"><w:r><w:t>ME}</w:t></w:r></w:hyperlink></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                        act = zabaputil_cl_util_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD not_a_placeholder.

    DATA(lv_xml) = body( `<w:p><w:r><w:t>{ not</w:t></w:r><w:r><w:t> one }</w:t></w:r>`
                      && `<w:r><w:t>{NA</w:t></w:r><w:r><w:t>ME</w:t></w:r></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                        act = zabaputil_cl_util_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD other_prefix.

    DATA(lv_xml) = `<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body>`
                && `<x:p><x:r><x:t>{#T_</x:t></x:r><x:r><x:t>ITEMS}</x:t></x:r></x:p></x:body></x:document>`.

    cl_abap_unit_assert=>assert_equals(
        exp = `<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body>`
           && `<x:p><x:r><x:t xml:space="preserve">{#T_ITEMS}</x:t></x:r></x:p></x:body></x:document>`
        act = zabaputil_cl_util_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD placeholder_syntax.

    LOOP AT VALUE string_table( ( `{NAME}` ) ( `{CUSTOMER-NAME}` ) ( `{#T_ITEMS}` ) ( `{/T_ITEMS}` ) ( `{?NOTE}` )
                                ( `{!NOTE}` ) ( `{NETWR:amount:WAERS}` ) ( `{RATE:number:2}` ) ( `{_A1}` ) ) INTO DATA(lv_yes).
      cl_abap_unit_assert=>assert_true( act = zabaputil_cl_util_docx_tpl=>is_placeholder( lv_yes )
                                        msg = lv_yes ).
    ENDLOOP.
    LOOP AT VALUE string_table( ( `{}` ) ( `{ NAME}` ) ( `{1A}` ) ( `{#}` ) ( `{NA ME}` ) ( `{A:b c}` ) ( `NAME` )
                                ( `{A` ) ( `{##A}` ) ( `{A&amp;}` ) ) INTO DATA(lv_no).
      cl_abap_unit_assert=>assert_false( act = zabaputil_cl_util_docx_tpl=>is_placeholder( lv_no )
                                         msg = lv_no ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
