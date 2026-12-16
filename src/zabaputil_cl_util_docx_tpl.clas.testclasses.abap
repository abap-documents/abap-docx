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
        result = `placeholder split table-row values`.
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
      WHEN `values`.
        result = `UEsDBBQAAAgIAAAAIQDHgfzeEAEAADQDAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbLWSPU8DMQxA9/6KKGvVS8uAEOq1Ax8jMJQfECW+u4jEjmK3XP89ul7p`.
        result = result && `gAplgNn2e2/wct2nqHZQOBDWelHNtQJ05AO2tX7dPM5utGKx6G0khFrvgfV6NVlu9hlY9Ski17oTybfGsOsgWa4oA/YpNlSSFa6otCZb92ZbMFfz+bVxhAIo`.
        result = result && `MxkYerW8h8Zuo6iHXgDHkAKRtbobFwdXrW3OMTgrgdDs0H+xzI6GqkA87HAXMk/7FLU5axgm3wuOd887KCV4UC+2yJNNUGvzTsUbT26bAKX6GXOmk5omODjd`.
        result = result && `D7RcyAFzwDbF6jRJNuD0UkcH1kNZ/H3GCL7ob4jkX/wj+Fd+JAH+n4ID+jPCHH5+NfkAUEsDBBQAAAgIAAAAIQA6SRuAtAAAACsBAAALAAAAX3JlbHMvLnJl`.
        result = result && `bHONz7GOwjAQBNCer7C2vzhQIITi0CAk2lP4AMveJBb2ruX1HeHvaSgAXXHtaPRG0x2WFNUvFglMBtZNCwrJsQ80GbgMp68dKKmWvI1MaOCOAod+1X1jtDUw`.
        result = result && `yRyyqCVFEgNzrXmvtbgZk5WGM9KS4sgl2SoNl0ln6652Qr1p260urwb0b6Y6ewPl7NeghnvG/9g8jsHhkd1PQqp/THw0QA22TFgN3Lh47Z9xs6QIuu/028V+`.
        result = result && `9QBQSwMEFAAACAgAAAAhAD17O+vOAAAAIgIAABwAAAB3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5yZWxzrdFBasMwEAXQfU4hZh/LTqGUEjmbUsi2uAcQ0tgW`.
        result = result && `kWaERinO7QsNhRhC6SLLP4v/Psz+sKSovrBIYDLQNS0oJMc+0GTgc3jfvoCSasnbyIQGLihw6Df7D4y2BiaZQxa1pEhiYK41v2otbsZkpeGMtKQ4ckm2SsNl`.
        result = result && `0tm6k51Q79r2WZfbDuhXneroDZSj70ANl4z/6eZxDA7f2J0TUr1D6BmtxwJqsGXCauCau2ZJEfR9f/dIf2Sut/41/+k/PdonrijrCT+n3xF69dl+8w1QSwME`.
        result = result && `FAAACAgAAAAhAAsYRHsMAgAAKQQAABEAAAB3b3JkL2RvY3VtZW50LnhtbI2TwU7jMBCG7zyF5fOWJICgeOsgoF1pDwXUwgOkySSxlHgse5qkW/HuKyfpQiuk`.
        result = result && `5TLWJDOf//mTmd11dcUasE6hljw6DzkDnWKmdCH52+uvyZQzR4nOkgo1SL4Dx+/is1krMky3NWhiXV1pJ1rJSyIjgsClJdSJO0cDuqurHG2dkDtHWwQt2sxY`.
        result = result && `TME5pYu6Ci7C8DqoE6X5iLHfwWCeqxTmo4ABYqFKSKF2pTLuQGsk31otRtSkVqlFhzlNUqxFU1c8nrVig9nOn8YH6wPFzzYDy/ZPb8uHxeqd5WjZ/vFt/fq8`.
        result = result && `XKwmT/fLxfss8HU+2j6aE4RXIJxJUpDcWHBgG+DxHBKP9YAf7AhxCC/9sQmG5y+jnv3T8+vJnccNDVi6r1ShWSuapJLcbQ1Yl1pliB/BckTSSLCCHCzoFFgr`.
        result = result && `VCZ5dCj7cpx4fz+frxbr9f8GNyqleNYIVyYGmAdvsIv8T7SrQPJWZVSKizA09LMEVZQkrkJD3LcQdLTBrr+v23SPqAk0nQp5wE6MFn4hJTjpDT5hg1HVUNvr`.
        result = result && `PJ7CQUqDSSUkGdjPFtHOgOQZ5Mm2Is5s75n9nfW2Da5+r+FiaDDF+g9r/dpE0W14zVkrSsmj6+nl9FCwTKznoJE8uopufIn1jn2kGyTC2iMur3xeQf7p7TCE`.
        result = result && `5Dfh1KeDxH9psaU+Dcfvfhg+OGxE8LHj8dlfUEsDBBQAAAgIAAAAIQBykD2wnQAAAL8AAAAQAAAAd29yZC9mb290ZXIxLnhtbB3IvQrCMBAA4L1PEbLbVAeR`.
        result = result && `krQg2E0HsQ8Q2vQHkrtwF2xFfHdpl2/4dL0GL96OeEYw8pgXUjjosJ9hNLJ9NYeLFJws9NYjOCM/jmVdZXoph0RiDR64XIycUoqlUtxNLljOMTpYgx+Qgk2c`.
        result = result && `I41qQeojYeeYZxiDV6eiOKtgZ5CVXsq4QRupahCTI/F9tPfr7fnTastN2o27Q6Iq+wNQSwMEFAAACAgAAAAhANAIV1naAAAAuAEAABIAAAB3b3JkL2Zvb3Ru`.
        result = result && `b3Rlcy54bWyNjsFqwzAMhu99CqN743SHMULsssN62y7bHsAkbmqIJWNpc8rYu48EtpVQxi4CSZ++X+1+iqN695kDoYFdVYPy2FEfcDDw+nLY3oFicdi7kdAb`.
        result = result && `OHuGvd20pTkSCZJ4VlMckZti4CSSGq25O/nouKLkcYrjkXJ0whXlQRfKfcrUeeaAQxz1TV3f6ugCgr1wqtLIOXkD7JPLTiiDKk3oDWx3C5jmkufyQ2jb6mWm`.
        result = result && `l7X+tV01d4QS8M1JIHxep9SrkKvwvwNn4/ptsYdv4OPp/vHhc76XP4wXDdvNF1BLAwQUAAAICAAAACEAv23q5ZoAAAC9AAAAEAAAAHdvcmQvaGVhZGVyMS54`.
        result = result && `bWwdyLEKwjAQANDdrwjZbaqDSEhbHBQXnfQDQnO2geQS7oKtiP8u7fKGZ7o5BvEGYp+wkbuqlgKwT87j0Mjn47I9SsHForMhITTyAyy7dmMmPToScwzIemrk`.
        result = result && `WErWSnE/QrRcpQw4x/BKFG3hKtGgpkQuU+qB2eMQg9rX9UFF61G2ZtJ5gRZKewXrgMT3frqdf0YttUireXV01G7+UEsBAhQAFAAACAgAAAAhAMeB/N4QAQAA`.
        result = result && `NAMAABMAAAAAAAAAAAAAAAAAAAAAAFtDb250ZW50X1R5cGVzXS54bWxQSwECFAAUAAAICAAAACEAOkkbgLQAAAArAQAACwAAAAAAAAAAAAAAAABBAQAAX3Jl`.
        result = result && `bHMvLnJlbHNQSwECFAAUAAAICAAAACEAPXs7684AAAAiAgAAHAAAAAAAAAAAAAAAAAAeAgAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc1BLAQIUABQA`.
        result = result && `AAgIAAAAIQALGER7DAIAACkEAAARAAAAAAAAAAAAAAAAACYDAAB3b3JkL2RvY3VtZW50LnhtbFBLAQIUABQAAAgIAAAAIQBykD2wnQAAAL8AAAAQAAAAAAAA`.
        result = result && `AAAAAAAAAGEFAAB3b3JkL2Zvb3RlcjEueG1sUEsBAhQAFAAACAgAAAAhANAIV1naAAAAuAEAABIAAAAAAAAAAAAAAAAALAYAAHdvcmQvZm9vdG5vdGVzLnht`.
        result = result && `bFBLAQIUABQAAAgIAAAAIQC/berlmgAAAL0AAAAQAAAAAAAAAAAAAAAAADYHAAB3b3JkL2hlYWRlcjEueG1sUEsFBgAAAAAHAAcAvwEAAP4HAAAAAA==`.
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


"! The data of the tests
CLASS ltcl_data DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    TYPES:
      BEGIN OF ty_s_customer,
        name TYPE string,
        city TYPE string,
      END OF ty_s_customer,
      BEGIN OF ty_s_values,
        number   TYPE n LENGTH 10,
        name     TYPE string,
        note     TYPE string,
        address  TYPE string,
        customer TYPE ty_s_customer,
      END OF ty_s_values.

    TYPES:
      BEGIN OF ty_s_formats,
        date     TYPE d,
        time     TYPE t,
        text     TYPE string,
        datum    TYPE c LENGTH 8,
        netwr    TYPE p LENGTH 15 DECIMALS 2,
        waers    TYPE c LENGTH 5,
        menge    TYPE p LENGTH 13 DECIMALS 3,
        meins    TYPE c LENGTH 3,
        rate     TYPE p LENGTH 8 DECIMALS 4,
      END OF ty_s_formats.

    "! The data of values.docx
    CLASS-METHODS values
      RETURNING
        VALUE(result) TYPE ty_s_values.

    "! Data with a value of every kind a format takes
    CLASS-METHODS formats
      RETURNING
        VALUE(result) TYPE ty_s_formats.

    "! A template of one part: the body given, the page size A4
    CLASS-METHODS template
      IMPORTING
        !body         TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

    "! The body of the main document of a filled template, between w:body and w:sectPr
    CLASS-METHODS body
      IMPORTING
        !docx         TYPE xstring
      RETURNING
        VALUE(result) TYPE string.

ENDCLASS.


CLASS ltcl_data IMPLEMENTATION.

  METHOD formats.

    result = VALUE #( date  = `20261216`
                      time  = `143005`
                      text  = `no date`
                      datum = `20270101`
                      netwr = `1234.50`
                      waers = `EUR`
                      menge = `12.5`
                      meins = `KG`
                      rate  = `19.5` ).

  ENDMETHOD.

  METHOD template.

    DATA(lv_types) = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                  && `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
                  && `<Default Extension="xml" ContentType="application/xml"/>`
                  && `<Override PartName="/word/document.xml"`
                  && ` ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`
                  && `</Types>`.
    DATA(lv_rels) = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                 && `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    DATA(lv_document) = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                     && `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`
                     && ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
                     && ` xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"`
                     && ` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
                     && ` xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>`
                     && body
                     && `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`.
    result = zabaputil_cl_util_docx_context=>zip_pack( VALUE #(
        ( name    = `[Content_Types].xml`
          content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_types ) )
        ( name    = `_rels/.rels`
          content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_rels ) )
        ( name    = `word/document.xml`
          content = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( lv_document ) ) ) ).

  ENDMETHOD.

  METHOD body.

    result = substring_before( val = substring_after( val = zabaputil_cl_util_docx_pkg=>load( docx )->get_text( `word/document.xml` )
                                                      sub = `<w:body>` )
                               sub = `<w:sectPr>` ).

  ENDMETHOD.

  METHOD values.

    result = VALUE #( number   = `0000004711`
                      name     = `ACME GmbH`
                      note     = `Terms & conditions <apply>`
                      address  = |Main Street 1\nExample Town|
                      customer = VALUE #( name = `Example AG`
                                          city = `Example Town` ) ).

  ENDMETHOD.

ENDCLASS.


"! An object whose public attributes are the data
CLASS ltcl_order DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    DATA name TYPE string VALUE `ACME GmbH`.
    DATA number TYPE i VALUE 4711.

    METHODS constructor.

  PRIVATE SECTION.

    DATA note TYPE string VALUE `private`.

ENDCLASS.


CLASS ltcl_order IMPLEMENTATION.

  METHOD constructor.

    " the private attribute is set, so that a template could show it
    note = `not to be shown`.

  ENDMETHOD.

ENDCLASS.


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

    METHODS every_document_fills FOR TESTING.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    INSERT VALUE #( name = `tpl-values`
                    docx = zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                             data     = ltcl_data=>values( ) )->document( )
                    text = VALUE #( ( `Order 0000004711 for Example AG` )
                                    ( `Dear ACME GmbH, Terms & conditions <apply>` )
                                    ( `Main Street 1\nExample Town` )
                                    ( `` ) ) ) INTO TABLE result.
    " the expected text in pieces: the downport writes an expression on one line
    DATA(ls_formats) = ltcl_data=>formats( ).
    DATA(lv_date) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( ls_formats-date ).
    DATA(lv_time) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( ls_formats-time ).
    DATA(lv_amount) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = ls_formats-netwr
                                                                            currency = `EUR` ).
    DATA(lv_quantity) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val  = ls_formats-menge
                                                                              unit = `KG` ).
    DATA(lv_rate) = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = ls_formats-rate
                                                                          decimals = 2 ).
    DATA(lv_template) = ltcl_data=>template( `<w:p><w:r><w:t>{DATE:date} {TIME:time}</w:t></w:r></w:p>`
                                          && `<w:p><w:r><w:t>{NETWR:amount:WAERS} {MENGE:quantity:MEINS}</w:t></w:r></w:p>`
                                          && `<w:p><w:r><w:t>{RATE:number:2}</w:t></w:r></w:p>` ).
    INSERT VALUE #( name = `tpl-formats`
                    docx = zabaputil_cl_util_docx_tpl=>fill( template = lv_template
                                                             data     = ls_formats )->document( )
                    text = VALUE #( ( |{ lv_date } { lv_time }| )
                                    ( |{ lv_amount } EUR { lv_quantity } KG| )
                                    ( lv_rate ) ) ) INTO TABLE result.
    INSERT VALUE #( name = `tpl-split`
                    docx = zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `split` )
                                                             data     = ltcl_data=>values( ) )->document( )
                    text = VALUE #( ( `Dear ACME GmbH,` )
                                    ( `Thank you for your order.` ) ) ) INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_fills.

    LOOP AT documents( ) INTO DATA(ls_document).
      cl_abap_unit_assert=>assert_char_np( act = zabaputil_cl_util_docx_pkg=>load( ls_document-docx )->get_text( `word/document.xml` )
                                           exp = `*{NAME}*`
                                           msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_values DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    "! A part of the template values.docx filled with the data of the tests
    CLASS-METHODS filled
      IMPORTING
        !part         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    METHODS body FOR TESTING.
    METHODS nested FOR TESTING.
    METHODS escaped FOR TESTING.
    METHODS line_break FOR TESTING.
    METHODS header_footer_footnote FOR TESTING.
    METHODS text_box FOR TESTING.
    METHODS object_data FOR TESTING.
    METHODS unknown_stays FOR TESTING.
    METHODS split_placeholder FOR TESTING.
    METHODS no_main_document FOR TESTING.
    METHODS missing_listed FOR TESTING.
    METHODS nothing_missing FOR TESTING.

ENDCLASS.


CLASS ltcl_values IMPLEMENTATION.

  METHOD filled.

    result = zabaputil_cl_util_docx_pkg=>load(
                 zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                   data     = ltcl_data=>values( ) )->document( ) )->get_text( part ).

  ENDMETHOD.

  METHOD body.

    cl_abap_unit_assert=>assert_char_cp( act = filled( `word/document.xml` )
                                         exp = `*<w:t xml:space="preserve">Dear ACME GmbH, </w:t>*` ).

  ENDMETHOD.

  METHOD nested.

    cl_abap_unit_assert=>assert_char_cp( act = filled( `word/document.xml` )
                                         exp = `*<w:t xml:space="preserve">Order 0000004711 for Example AG</w:t>*` ).

  ENDMETHOD.

  METHOD escaped.

    cl_abap_unit_assert=>assert_char_cp(
        act = filled( `word/document.xml` )
        exp = `*<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Terms &amp; conditions &lt;apply&gt;</w:t>*` ).

  ENDMETHOD.

  METHOD line_break.

    cl_abap_unit_assert=>assert_char_cp(
        act = filled( `word/document.xml` )
        exp = `*<w:r><w:t xml:space="preserve">Main Street 1</w:t><w:br/><w:t xml:space="preserve">Example Town</w:t></w:r>*` ).

  ENDMETHOD.

  METHOD header_footer_footnote.

    cl_abap_unit_assert=>assert_char_cp( act = filled( `word/header1.xml` )
                                         exp = `*<w:t xml:space="preserve">Header ACME GmbH</w:t>*` ).
    cl_abap_unit_assert=>assert_char_cp( act = filled( `word/footer1.xml` )
                                         exp = `*<w:t xml:space="preserve">Footer 0000004711</w:t>*` ).
    cl_abap_unit_assert=>assert_char_cp( act = filled( `word/footnotes.xml` )
                                         exp = `*<w:t xml:space="preserve">Footnote ACME GmbH</w:t>*` ).

  ENDMETHOD.

  METHOD text_box.

    cl_abap_unit_assert=>assert_char_cp( act = filled( `word/document.xml` )
                                         exp = `*<w:txbxContent><w:p><w:r><w:t xml:space="preserve">Box: ACME GmbH</w:t>*` ).

  ENDMETHOD.

  METHOD object_data.

    DATA(lo_order) = NEW ltcl_order( ).
    DATA(lv_xml) = zabaputil_cl_util_docx_pkg=>load(
                       zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                         data     = lo_order )->document( ) )->get_text( `word/document.xml` ).

    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*Dear ACME GmbH, *` ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*Order 4711 for {CUSTOMER-NAME}*` ).
    " a private attribute is no value
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<w:t>{NOTE}</w:t>*` ).

  ENDMETHOD.

  METHOD unknown_stays.

    TYPES: BEGIN OF ty_s_other,
             other TYPE string,
           END OF ty_s_other.

    DATA(lv_template) = ltcl_files=>docx( `values` ).
    DATA(lo_template) = zabaputil_cl_util_docx_pkg=>load( lv_template ).
    DATA(lo_filled) = zabaputil_cl_util_docx_pkg=>load(
                          zabaputil_cl_util_docx_tpl=>fill( template = lv_template
                                                            data     = VALUE ty_s_other( other = `x` ) )->document( ) ).

    " nothing to put in: every part as it was
    LOOP AT lo_template->parts( ) INTO DATA(ls_part).
      cl_abap_unit_assert=>assert_equals( exp = lo_template->get( ls_part-name )
                                          act = lo_filled->get( ls_part-name )
                                          msg = ls_part-name ).
    ENDLOOP.

  ENDMETHOD.

  METHOD split_placeholder.

    DATA(lv_xml) = zabaputil_cl_util_docx_pkg=>load(
                       zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `split` )
                                                         data     = ltcl_data=>values( ) )->document( ) )->get_text( `word/document.xml` ).

    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Dear ACME GmbH</w:t>*` ).

  ENDMETHOD.

  METHOD missing_listed.

    DATA(lo_filled) = zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                        data     = NEW ltcl_order( ) ).

    " once each, in the order of the text; NOTE is private to the object
    cl_abap_unit_assert=>assert_equals( exp = VALUE string_table( ( `{CUSTOMER-NAME}` ) ( `{NOTE}` ) ( `{ADDRESS}` ) )
                                        act = lo_filled->missing( ) ).

  ENDMETHOD.

  METHOD nothing_missing.

    cl_abap_unit_assert=>assert_initial( zabaputil_cl_util_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                                           data     = ltcl_data=>values( ) )->missing( ) ).

  ENDMETHOD.

  METHOD no_main_document.

    DATA(lv_ct) = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( `<Types/>` ).
    TRY.
        zabaputil_cl_util_docx_tpl=>fill( template = zabaputil_cl_util_docx_context=>zip_pack( VALUE #(
                                                         ( name = `[Content_Types].xml` content = lv_ct ) ) )
                                          data     = ltcl_data=>values( ) ).
        cl_abap_unit_assert=>fail( `no exception for a package without a main document` ).
      CATCH zabaputil_cx_util_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*main document*` ).
    ENDTRY.

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_formats DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    "! The text a placeholder in a paragraph of its own is filled with
    CLASS-METHODS filled
      IMPORTING
        !placeholder  TYPE string
      RETURNING
        VALUE(result) TYPE string.

    METHODS date FOR TESTING.
    METHODS date_in_text FOR TESTING.
    METHODS no_date FOR TESTING.
    METHODS time FOR TESTING.
    METHODS number FOR TESTING.
    METHODS amount FOR TESTING.
    METHODS amount_literal FOR TESTING.
    METHODS quantity FOR TESTING.
    METHODS unknown_format FOR TESTING.

ENDCLASS.


CLASS ltcl_formats IMPLEMENTATION.

  METHOD filled.

    DATA(lv_body) = ltcl_data=>body( zabaputil_cl_util_docx_tpl=>fill(
                                         template = ltcl_data=>template( |<w:p><w:r><w:t>{ placeholder }</w:t></w:r></w:p>| )
                                         data     = ltcl_data=>formats( ) )->document( ) ).
    result = substring_before( val = substring_after( val = lv_body
                                                      sub = `<w:t` )
                               sub = `</w:t>` ).
    result = substring_after( val = result
                              sub = `>` ).

  ENDMETHOD.

  METHOD date.

    DATA lv_date TYPE d VALUE `20261216`.
    DATA(lv_text) = filled( `{DATE:date}` ).
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( lv_date )
                                        act = lv_text ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_text
                                         exp = `*2026*` ).

  ENDMETHOD.

  METHOD date_in_text.

    DATA lv_date TYPE d VALUE `20270101`.
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( lv_date )
                                        act = filled( `{DATUM:date}` ) ).

  ENDMETHOD.

  METHOD no_date.

    cl_abap_unit_assert=>assert_equals( exp = `{TEXT:date}`
                                        act = filled( `{TEXT:date}` ) ).

  ENDMETHOD.

  METHOD time.

    DATA lv_time TYPE t VALUE `143005`.
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( lv_time )
                                        act = filled( `{TIME:time}` ) ).

  ENDMETHOD.

  METHOD number.

    DATA(ls_data) = ltcl_data=>formats( ).
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = ls_data-rate
                                                                                                    decimals = 2 )
                                        act = filled( `{RATE:number:2}` ) ).
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( ls_data-rate )
                                        act = filled( `{RATE:number}` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `{RATE:number:x}`
                                        act = filled( `{RATE:number:x}` ) ).

  ENDMETHOD.

  METHOD amount.

    DATA(ls_data) = ltcl_data=>formats( ).
    DATA(lv_text) = filled( `{NETWR:amount:WAERS}` ).
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = ls_data-netwr
                                                                                                    currency = `EUR` ) && ` EUR`
                                        act = lv_text ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_text
                                         exp = `*234*50 EUR` ).

  ENDMETHOD.

  METHOD amount_literal.

    DATA(ls_data) = ltcl_data=>formats( ).
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val      = ls_data-netwr
                                                                                                    currency = `USD` ) && ` USD`
                                        act = filled( `{NETWR:amount:USD}` ) ).

  ENDMETHOD.

  METHOD quantity.

    DATA(ls_data) = ltcl_data=>formats( ).
    cl_abap_unit_assert=>assert_equals( exp = zabaputil_cl_util_docx_context=>conv_get_text_by_user( val  = ls_data-menge
                                                                                                    unit = `KG` ) && ` KG`
                                        act = filled( `{MENGE:quantity:MEINS}` ) ).

  ENDMETHOD.

  METHOD unknown_format.

    cl_abap_unit_assert=>assert_equals( exp = `{TEXT:upper}`
                                        act = filled( `{TEXT:upper}` ) ).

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
