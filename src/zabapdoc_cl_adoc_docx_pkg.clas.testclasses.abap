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

    DATA lv_base64 TYPE string.
    lv_base64 = docx_base64( name ).
    cl_abap_unit_assert=>assert_not_initial( act = lv_base64
                                             msg = |no document { name } in test/| ).
    result = zabapdoc_cl_adoc_docx_context=>conv_decode_x_base64( lv_base64 ).

  ENDMETHOD.

  METHOD word_names.

    DATA lv_names TYPE string.
    lv_names = word_base64( `*` ).
    IF lv_names IS NOT INITIAL.
      SPLIT lv_names AT ` ` INTO TABLE result.
    ENDIF.

  ENDMETHOD.

  METHOD word.

    result = zabapdoc_cl_adoc_docx_context=>conv_decode_x_base64( word_base64( name ) ).

  ENDMETHOD.

  METHOD docx_base64.

    " BEGIN GENERATED files=docx - npm run test-files writes this from test/*.docx
    CASE name.
      WHEN `*`.
        result = `image picture-bookmark placeholder read split table-row values`.
      WHEN `image`.
        result = `UEsDBBQAAAgIAAAAIQCgpfcK/AAAAOEBAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbH2RzU7DMBCE730Ky1dUO3BACCXpgZ8jcCgPsLI3iYW9trxuSN8euYUe`.
        result = result && `qpbrzs58O9p2swQvZszsInXyVjVSIJloHY2d/Ny+rh+k4AJkwUfCTu6R5aZftdt9QhZL8MSdnEpJj1qzmTAAq5iQluCHmAMUVjGPOoH5ghH1XdPcaxOpIJV1`.
        result = result && `qRmyb59xgJ0v4mUpSMdDMnqW4um4WFmdhJS8M1BcJD2TPaOsfwkqoz/s8OQS3yzBS32RUJXrgOu+ROOZz4XarM51377PmLOzKD4glzcI2En9HbPVNppdQCrq`.
        result = result && `f/CFZnEYnMGTv6alHA0yOxqDVyclgKO/xvrwoH71A1BLAwQUAAAICAAAACEAOkkbgLQAAAArAQAACwAAAF9yZWxzLy5yZWxzjc+xjsIwEATQnq+wtr84UCCE`.
        result = result && `4tAgJNpT+ADL3iQW9q7l9R3h72koAF1x7Wj0RtMdlhTVLxYJTAbWTQsKybEPNBm4DKevHSiplryNTGjgjgKHftV9Y7Q1MMkcsqglRRIDc615r7W4GZOVhjPS`.
        result = result && `kuLIJdkqDZdJZ+uudkK9adutLq8G9G+mOnsD5ezXoIZ7xv/YPI7B4ZHdT0Kqf0x8NEANtkxYDdy4eO2fcbOkCLrv9NvFfvUAUEsDBBQAAAgIAAAAIQBX9H+8`.
        result = result && `tQAAACEBAAAcAAAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc43PMU7EMBCF4X5PYU1PnFAghOJss0LaFoUDjOyJY2HPWB6DsrenoGElCtpXfE//fD5K`.
        result = result && `Nl/UNAk7mIYRDLGXkDg6eF9fH57BaEcOmIXJwY0UzstpfqOMPQnrnqqao2RWB3vv9cVa9TsV1EEq8VHyJq1g10FatBX9B0ayj+P4ZNtvA5Y701yDg3YNE5j1`.
        result = result && `Vuk/tmxb8nQR/1mI+x8XNhWMBGbFFqk7KBQS/ozTUDmCXWZ7F7acvgFQSwMEFAAACAgAAAAhAKFozTF2AgAASQgAABEAAAB3b3JkL2RvY3VtZW50LnhtbO1W`.
        result = result && `XW/bIBR9769A7HnBbrsutYKrTv1QpaSN2ux5InBtI9mAgMTOqv73CdtJnK2aqu5hD9vL5Vxz7+EAR8KTi6Yq0Rqsk1pRHI8ijEBxLaTKKf66uPk4xsh5pgQr`.
        result = result && `tQKKN+DwRXo0qROh+aoC5VFTlcolNcWF9yYhxPECKuZG2oBqqjLTtmLejbTNSa2tMFZzcE6qvCrJcRSdkYpJhXsa+xYanWWSw1UvoCOxUDIvtXKFNG7LVpu3`.
        result = result && `0AnL6oGcQ5FX3eSWkb2DcLg/I/k7GIzkfmUBp5M6WWqxCaMJwYbQXkHiDONAsbHgwK4Bp1Od6wRNSJ34NES7a+jZ00ltEqlKqQAJ6fyC4gi36MsOTXfoMaC2`.
        result = result && `BRof7p03FMfn0acowohvdpi0NULzuUVSUBxjpFgFFM+7TaAYIwGOW4qfpw+3Dy+hgyW5ZaaQfACvmGdoZeUfnZeRPJx5B9R6Lvncdgm/X/cKo61CWbEc4pFR`.
        result = result && `edC0LQotJJ2QXxiWpTQ3siyD5oCRTaBagqDY3om425bzFjwvAsxkWT4C94FrMEEOqULmTFiCJU1mqzDqLENNq3MTYksMze9ugOybjXX+FnSFAqDYAvc4fGfr`.
        result = result && `qeu1bEt6Md3yZHd05OBKhnnw1dZCrcd2zur8RnqbDryaPn9YfLtbXM+eXg6s+Urp67Z+nl0u7h9f/r6xj3829vHe2Hezy9vr/87+x5xN3urs9FqJV2sccD9v`.
        result = result && `a0z+9B3V4VmN4/PoDKM6KSiOz8Yn49aJiclnzKI68dpQHJ/Gn0OJlXnh9+lSe6+rQHFyGvISssFsAUyApfhzNA5pprUfpPnKt2l36ntpZPsEkf0/QHr0A1BL`.
        result = result && `AwQUAAAICAAAACEAtNSgbUkAAABJAAAAFQAAAHdvcmQvbWVkaWEvaW1hZ2UxLnBuZ+sM8HPn5ZLiYmBg4PX0cAliYGBgAWEOJgYGBrXJnJoMDAwCni6OIRW3`.
        result = result && `kgM8IhjceY4UMpxxFmKM2GocwcDAwODp6ueyzimhCQBQSwECFAAUAAAICAAAACEAoKX3CvwAAADhAQAAEwAAAAAAAAAAAAAAAAAAAAAAW0NvbnRlbnRfVHlw`.
        result = result && `ZXNdLnhtbFBLAQIUABQAAAgIAAAAIQA6SRuAtAAAACsBAAALAAAAAAAAAAAAAAAAAC0BAABfcmVscy8ucmVsc1BLAQIUABQAAAgIAAAAIQBX9H+8tQAAACEB`.
        result = result && `AAAcAAAAAAAAAAAAAAAAAAoCAAB3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5yZWxzUEsBAhQAFAAACAgAAAAhAKFozTF2AgAASQgAABEAAAAAAAAAAAAAAAAA`.
        result = result && `+QIAAHdvcmQvZG9jdW1lbnQueG1sUEsBAhQAFAAACAgAAAAhALTUoG1JAAAASQAAABUAAAAAAAAAAAAAAAAAngUAAHdvcmQvbWVkaWEvaW1hZ2UxLnBuZ1BL`.
        result = result && `BQYAAAAABQAFAEYBAAAaBgAAAAA=`.
      WHEN `picture-bookmark`.
        result = `UEsDBBQAAAgIAAAAIQCgpfcK/AAAAOEBAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbH2RzU7DMBCE730Ky1dUO3BACCXpgZ8jcCgPsLI3iYW9trxuSN8euYUe`.
        result = result && `qpbrzs58O9p2swQvZszsInXyVjVSIJloHY2d/Ny+rh+k4AJkwUfCTu6R5aZftdt9QhZL8MSdnEpJj1qzmTAAq5iQluCHmAMUVjGPOoH5ghH1XdPcaxOpIJV1`.
        result = result && `qRmyb59xgJ0v4mUpSMdDMnqW4um4WFmdhJS8M1BcJD2TPaOsfwkqoz/s8OQS3yzBS32RUJXrgOu+ROOZz4XarM51377PmLOzKD4glzcI2En9HbPVNppdQCrq`.
        result = result && `f/CFZnEYnMGTv6alHA0yOxqDVyclgKO/xvrwoH71A1BLAwQUAAAICAAAACEAOkkbgLQAAAArAQAACwAAAF9yZWxzLy5yZWxzjc+xjsIwEATQnq+wtr84UCCE`.
        result = result && `4tAgJNpT+ADL3iQW9q7l9R3h72koAF1x7Wj0RtMdlhTVLxYJTAbWTQsKybEPNBm4DKevHSiplryNTGjgjgKHftV9Y7Q1MMkcsqglRRIDc615r7W4GZOVhjPS`.
        result = result && `kuLIJdkqDZdJZ+uudkK9adutLq8G9G+mOnsD5ezXoIZ7xv/YPI7B4ZHdT0Kqf0x8NEANtkxYDdy4eO2fcbOkCLrv9NvFfvUAUEsDBBQAAAgIAAAAIQBX9H+8`.
        result = result && `tQAAACEBAAAcAAAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc43PMU7EMBCF4X5PYU1PnFAghOJss0LaFoUDjOyJY2HPWB6DsrenoGElCtpXfE//fD5K`.
        result = result && `Nl/UNAk7mIYRDLGXkDg6eF9fH57BaEcOmIXJwY0UzstpfqOMPQnrnqqao2RWB3vv9cVa9TsV1EEq8VHyJq1g10FatBX9B0ayj+P4ZNtvA5Y701yDg3YNE5j1`.
        result = result && `Vuk/tmxb8nQR/1mI+x8XNhWMBGbFFqk7KBQS/ozTUDmCXWZ7F7acvgFQSwMEFAAACAgAAAAhAHTNWG10AgAAMQYAABEAAAB3b3JkL2RvY3VtZW50LnhtbKVU`.
        result = result && `XU/bMBR951dY3vPqZDAoUVPEBExIgKrSPU+u7SQW8cdst0mH+O/TzVdTDQ3EXuxz43uPj3OPPbuoVYm2wnlpdIrjSYSR0MxwqfMU/1jdfJ5i5APVnJZGixTv`.
        result = result && `hMcX86NZlXDDNkrogGpVap9UKS5CsAkhnhVCUT8xVuhalZlxigY/MS4nlXHcOsOE91LnqiRfouiUKCo17mjce2hMlkkmrjoBLYkTJQ3SaF9I63u2yr6Hjjta`.
        result = result && `jeQcirxqF3tG+gHC8fmsZB9gsJKFjRN4PquSteE7mG0bmCdF3dNjoC6gKpE8xRFGVaKpEikOxmICeQ6GML8NQvkZAQijG1Ncaz4QkGbZDtt05c+fVj9vV9f3`.
        result = result && `jy8HHAeprymK94pkEOpA0vP95eph+fKmqHhU1f2d+ayyidSl1AJx6cOqOTugbwO6G9ASUFMi6gC+ZXWK4/PoaxRhxHYDJk0ON2zhUCe+lb5om4BijLjwzKX4`.
        result = result && `EvlfG+oE1NAkd9QWko3gFQ0UbZz8r45bycA1LdDbhWQL1wbsYdtpjHqNUtFcxBOrc9DUJ0EJtPQvhnUp7Y0sS9AMGLlEqLXgKXa3PG6P5YMTgRUAM1mWS8EC`.
        result = result && `cI0WyCEVRN7CFjSpM6dgNlmG6kbnrvMXhTb8owdkX2ydD9+FUQhAip1gAcN3ur3znZY+pRPTbk+GX0cOWjKOwXK9iRr7Dd56xdu9Zcnb16BLvdb81RwvWFg0`.
        result = result && `OTZ//I0qeD7j+Dw6hZtSpDg+nR5PW8fb/J46VCXB2BTHJ/EZpDiZF2Efrk0IRgHF8QnEpchGq4WgXLgUn0VTCDNjwijMN6EJ+1vfSyP9U0P2b/386A9QSwME`.
        result = result && `FAAACAgAAAAhALTUoG1JAAAASQAAABUAAAB3b3JkL21lZGlhL2ltYWdlMS5wbmfrDPBz5+WS4mJgYOD19HAJYmBgYAFhDiYGBga1yZyaDAwMAp4ujiEVt5ID`.
        result = result && `PCIY3HmOFDKccRZijNhqHMHAwMDg6ernss4poQkAUEsBAhQAFAAACAgAAAAhAKCl9wr8AAAA4QEAABMAAAAAAAAAAAAAAAAAAAAAAFtDb250ZW50X1R5cGVz`.
        result = result && `XS54bWxQSwECFAAUAAAICAAAACEAOkkbgLQAAAArAQAACwAAAAAAAAAAAAAAAAAtAQAAX3JlbHMvLnJlbHNQSwECFAAUAAAICAAAACEAV/R/vLUAAAAhAQAA`.
        result = result && `HAAAAAAAAAAAAAAAAAAKAgAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc1BLAQIUABQAAAgIAAAAIQB0zVhtdAIAADEGAAARAAAAAAAAAAAAAAAAAPkC`.
        result = result && `AAB3b3JkL2RvY3VtZW50LnhtbFBLAQIUABQAAAgIAAAAIQC01KBtSQAAAEkAAAAVAAAAAAAAAAAAAAAAAJwFAAB3b3JkL21lZGlhL2ltYWdlMS5wbmdQSwUG`.
        result = result && `AAAAAAUABQBGAQAAGAYAAAAA`.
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
      WHEN `read`.
        result = `UEsDBBQAAAgIAAAAIQCMoUybFQEAAKACAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbK2Sy04DMQxF9/2KKNtqJoUFQqjTLngsoYvyAVHimYlI7Ch2y/Tv0bSl`.
        result = result && `SKgUIbG27z1HsufLIUW1hcKBsNFX9UwrQEc+YNfo1/VTdasVi0VvIyE0egesl4vJfL3LwGpIEbnRvUi+M4ZdD8lyTRlwSLGlkqxwTaUz2bo324G5ns1ujCMU`.
        result = result && `QKlk7NCL+QO0dhNFPQ4CeBApEFmr+8PiyGq0zTkGZyUQmi36b5TqSKgLxP0O9yHzdEhRm7OEcfIz4Jh72UIpwYNa2SLPNkGjzTsVbzy5TQKU+nLNGU9q2+Dg`.
        result = result && `lB/bciEHzAG7FOvTJNmA0988WHYR+P8tDr2X8J7cqlBm46jA3wU+zzWmq1woQ5HwRTT7/1pMPgBQSwMEFAAACAgAAAAhAAil02vWAAAAvAEAAAsAAABfcmVs`.
        result = result && `cy8ucmVsc42QwUoDMRCG732KMPdutj2ISNNeROhNZH2AIZndDSaZMBN1+/aCKFqp0Ovw8/3fP7vDkpN5I9HIxcGm68FQ8RximRw8Dw/rWzDasARMXMjBiRQO`.
        result = result && `+9XuiRK2yEXnWNUsORV1MLdW76xVP1NG7bhSWXIaWTI27VgmW9G/4ER22/c3Vn4zYH/GNMfgQI5hA2Y4VbqGzeMYPd2zf81U2oWKPwkwA8pEzcE7S7Dh69wt`.
        result = result && `OYG9bLO93ub/pTZTw4ANrWehdRWuJC2S/ggF9o/CVT8T30L27Of71QdQSwMEFAAACAgAAAAhAKSyeks0AQAAKAIAABEAAABkb2NQcm9wcy9jb3JlLnhtbI2R`.
        result = result && `XUvDMBSG7/crSu7bJJ0bI7Qd4pw3CoITxbuQnG3BfJHEtfv30rp1il54+77PeTiHUy07o7MDhKicrREtCMrACieV3dXoebPOFyiLiVvJtbNQoyNEtGwmlfBM`.
        result = result && `uACPwXkISUHMOqNtZMLXaJ+SZxhHsQfDY+E82M7orQuGp1i4sMOei3e+A1wSMscGEpc8cdwLcz8a0Ukpxaj0H0EPAikwaDBgU8S0oPjCJggm/jkwNCPZRTVS`.
        result = result && `bdsW7XTgSkIofn24fxqWz5XtjxeAmkoKllTS0KxAqwOEY2ZdggqPeU+IADy50Nx23HgN2fXdAJzj6rTfVwAy66Ji6eihRufmZXqz2qxRU5JynlOak3JDFozO`.
        result = result && `GCFvvevH/EVonFRb9Q9jmRO6oXM2Jexq9s14FjQV/vXbZvIJUEsDBBQAAAgIAAAAIQAC0UDN2gAAAL4BAAAcAAAAd29yZC9fcmVscy9kb2N1bWVudC54bWwu`.
        result = result && `cmVsc62QwUoDMRRF9/2K8PbOm3YhUprpRoUu3Mj4ASF5MxOa5IW8KJm/FxXRQhcuXF4unHO5h2OLQb1REc9Jw7brQVGy7HyaNbyMjzd3oKSa5EzgRBpWEjgO`.
        result = result && `m8MzBVM9J1l8FtViSKJhqTXvEcUuFI10nCm1GCYu0VTpuMyYjT2bmXDX97dYfjNguGCqk9NQTm4Lalwz/YXN0+Qt3bN9jZTqFQVKXQMJqNGUmaqGr9y1GACv`.
        result = result && `63f/qV/WTCX4dP5Z8IGVPSI1E3OgznLE7/aJHWl4aJVKMp8L8eL1YfMOUEsDBBQAAAgIAAAAIQBQPEOEqQIAAPkIAAARAAAAd29yZC9kb2N1bWVudC54bWy1`.
        result = result && `Vk1z2jAUvOdXaHToDWSTmTR1sDMpSZMc0mlLOjnL9sPWVF8jvdimv75jbFxCgTSdcpHA7Nvdt5IlppeNkqQC54XRMQ3HASWgM5MLXcT0++On0TklHrnOuTQa`.
        result = result && `YroETy+Tk2kd5SZ7VqCRNEpqH9UxLRFtxJjPSlDcj40F3Si5ME5x9GPjClYbl1tnMvBe6EJJNgmCM6a40LSncX9DYxYLkcF1b6AjcSA5CqN9Kaxfs1UxfXY6`.
        result = result && `6qlGSmTOeLPAUWZUVClJk2kdpSZftrNdDV/caprjUgKpo4rLmD4KlEBZMmUDYDVgcg1SVOCWRBuE9mdcgVwHPcx6B7yNOdxF3PqPvOUZxNQ68OAqoMnV7OGG`.
        result = result && `vFBZD11t2jH13zC5VendflM96DNXEO0iRd7ytc9vGq6sBHJ12+PqKHXsgNEHLjSZowNAEpJ3XNkLMnnNyW6qOcB2y+XSgpNC/yAuEnlM3X0+oRsdYQnEiz/X`.
        result = result && `Y6gbsFZkmEyryJfcAmm5UtOE7Y5fSohpLXIsozAILF6UIIoSo0lgkbYlCA2mplkpNmkzMxpB43a4QhNOUtPs6J1tFbINTtZb6rArky+XJhnvTBNT2U/9Fkjl`.
        result = result && `E6nbd/NDEASU1BEuLcQ0b3i/6zaht07k7cfCiXxmZFd42haytz5mLwixU8i6sdfLnjZKtp11tHPL9fptmaxp+/rNlO8RFOE6J4ojOMHlnrizt9rYo/f1mWsU`.
        result = result && `uNwvw4am/6H16gFcMRwTDjxyhwfshMGR+70ahcGxNU6PGuaWLvu/3j+OJkfP5/2rB7kVkIF/NUY2HBM+x37q5LgU3K+33Uya9o7uHQ0Yn+P2UXfocpvsvDW/`.
        result = result && `QcFdvsfqpgIbTNrVYnrIeh+2mP/sQgzDD8FZm2IZ0/Ds/PR8bbnHsvUNz37/Z0lOfgFQSwMEFAAACAgAAAAhAF6q4RHjAAAAQAIAAA8AAAB3b3JkL3N0eWxl`.
        result = result && `cy54bWy1kMFOwzAMhu97ish3mrUHhKqmuyG4wGU8gGm8tlLiRHFY27dH3dguEwIJcbN/298nudnN3qkjJRkDGyiLLSjiLtiRewNv+8e7B1CSkS26wGRgIYFd`.
        result = result && `u2mmWvLiSNTsHUs9GRhyjrXW0g3kUYoQiWfvDiF5zFKE1OspJBtT6Ehk5N47XW2399rjyNBegGqq8xLJQMSEfcI4gJpqSwf8cNlAuXanxWdr4GWFu9Mxo19v`.
        result = result && `j+iusW4b/bX8A/4K3I/Z0Q3vnOo1fkch+8p/Nz0Rrj8ub2TDeaDK/xFW3wqrXwsvlbSbT1BLAQIUABQAAAgIAAAAIQCMoUybFQEAAKACAAATAAAAAAAAAAAA`.
        result = result && `AAAAAAAAAABbQ29udGVudF9UeXBlc10ueG1sUEsBAhQAFAAACAgAAAAhAAil02vWAAAAvAEAAAsAAAAAAAAAAAAAAAAARgEAAF9yZWxzLy5yZWxzUEsBAhQA`.
        result = result && `FAAACAgAAAAhAKSyeks0AQAAKAIAABEAAAAAAAAAAAAAAAAARQIAAGRvY1Byb3BzL2NvcmUueG1sUEsBAhQAFAAACAgAAAAhAALRQM3aAAAAvgEAABwAAAAA`.
        result = result && `AAAAAAAAAAAAqAMAAHdvcmQvX3JlbHMvZG9jdW1lbnQueG1sLnJlbHNQSwECFAAUAAAICAAAACEAUDxDhKkCAAD5CAAAEQAAAAAAAAAAAAAAAAC8BAAAd29y`.
        result = result && `ZC9kb2N1bWVudC54bWxQSwECFAAUAAAICAAAACEAXqrhEeMAAABAAgAADwAAAAAAAAAAAAAAAACUBwAAd29yZC9zdHlsZXMueG1sUEsFBgAAAAAGAAYAfwEA`.
        result = result && `AKQIAAAAAA==`.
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


"! The documents the tests of this class write, for the reference tools of
"! the workflow docx_validate (.github/scripts/docx-validate.mjs)
CLASS ltcl_output DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    TYPES:
      BEGIN OF ty_s_document,
        "! the name of the file, without .docx
        name     TYPE string,
        "! the document
        docx     TYPE xstring,
        "! the text the tools must read: a line per paragraph of the body,
        "! a table row as | cell | cell |
        text     TYPE string_table,
        "! the document it was made from without a change, when the tools
        "! must read the same text in both
        original TYPE xstring,
      END OF ty_s_document,
      ty_t_document TYPE STANDARD TABLE OF ty_s_document WITH DEFAULT KEY.

    CLASS-METHODS documents
      RETURNING
        VALUE(result) TYPE ty_t_document.

  PRIVATE SECTION.

    CONSTANTS c_custom_xml TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml`.

    METHODS every_document_loads FOR TESTING.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    " the documents written by hand, loaded and rendered without a change
    DATA temp1 TYPE string_table.
    DATA lt_text LIKE temp1.
    DATA temp2 TYPE string_table.
    DATA temp3 LIKE temp2.
    DATA lv_name LIKE LINE OF temp3.
      DATA lv_docx TYPE xstring.
      DATA temp4 TYPE ltcl_output=>ty_s_document.
      DATA temp9 TYPE string_table.
      DATA temp8 TYPE string_table.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp5 TYPE ltcl_output=>ty_s_document.
    DATA temp6 TYPE string_table.
      DATA temp7 TYPE ltcl_output=>ty_s_document.
    CLEAR temp1.
    INSERT `Dear {NAME},` INTO TABLE temp1.
    INSERT `Thank you for your order.` INTO TABLE temp1.
    lt_text = temp1.
    CLEAR temp2.
    INSERT `placeholder` INTO TABLE temp2.
    INSERT `split` INTO TABLE temp2.
    INSERT `table-row` INTO TABLE temp2.
    temp3 = temp2.
    LOOP AT temp3 INTO lv_name.
      lv_docx = ltcl_files=>docx( lv_name ).
      CLEAR temp4.
      temp4-name = |pkg-{ lv_name }|.
      temp4-docx = zabapdoc_cl_adoc_docx_pkg=>load( lv_docx )->render( ).
      temp4-original = lv_docx.
      CLEAR temp9.
      INSERT `Delivery note {NUMBER}` INTO TABLE temp9.
      INSERT `| Item | Material | Quantity |` INTO TABLE temp9.
      INSERT `| {#T_ITEMS}{POSNR} | {MATNR} | {MENGE}{/T_ITEMS} |` INTO TABLE temp9.
      INSERT `ACME GmbH` INTO TABLE temp9.
      IF lv_name = `table-row`.
        temp8 = temp9.
      ELSE.
        temp8 = lt_text.
      ENDIF.
      temp4-text = temp8.
      INSERT temp4 INTO TABLE result.
    ENDLOOP.

    " a part and its relationship added: a custom XML part of the main document
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).
    lo_pkg->add( name         = `customXml/item1.xml`
                 content      = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string(
                                    `<order xmlns="urn:example:order"><customer>Example AG</customer></order>` )
                 content_type = `application/xml` ).
    lo_pkg->add_rel( part   = `word/document.xml`
                     type   = c_custom_xml
                     target = `../customXml/item1.xml` ).
    CLEAR temp5.
    temp5-name = `pkg-added-part`.
    temp5-docx = lo_pkg->render( ).
    temp5-text = lt_text.
    INSERT temp5 INTO TABLE result.

    " the documents saved by Word, loaded and rendered without a change
    temp6 = ltcl_files=>word_names( ).
    LOOP AT temp6 INTO lv_name.
      lv_docx = ltcl_files=>word( lv_name ).
      CLEAR temp7.
      temp7-name = |pkg-word-{ lv_name }|.
      temp7-docx = zabapdoc_cl_adoc_docx_pkg=>load( lv_docx )->render( ).
      temp7-original = lv_docx.
      INSERT temp7 INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD every_document_loads.

    DATA temp8 TYPE ltcl_output=>ty_t_document.
    DATA ls_document LIKE LINE OF temp8.
      DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    temp8 = documents( ).
    LOOP AT temp8 INTO ls_document.
      lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ls_document-docx ).
      cl_abap_unit_assert=>assert_true( act = lo_pkg->has( `word/document.xml` )
                                        msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_pkg DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    CONSTANTS:
      c_main   TYPE string VALUE `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`,
      c_rels   TYPE string VALUE `application/vnd.openxmlformats-package.relationships+xml`,
      c_office TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`.

    "! A package of the given files, zipped here
    CLASS-METHODS zip
      IMPORTING
        !files        TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file
      RETURNING
        VALUE(result) TYPE xstring.

    "! A package of a document with an image and a link, its parts written here
    CLASS-METHODS with_image
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_pkg.

    "! Every part of expected has the same bytes in actual, and actual has no other
    CLASS-METHODS assert_same_parts
      IMPORTING
        !expected TYPE REF TO zabapdoc_cl_adoc_docx_pkg
        !actual   TYPE REF TO zabapdoc_cl_adoc_docx_pkg
        !msg      TYPE string OPTIONAL.

    CLASS-METHODS utf8
      IMPORTING
        !val          TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

    METHODS load_parts FOR TESTING.
    METHODS load_no_zip FOR TESTING.
    METHODS load_no_content_types FOR TESTING.
    METHODS get_part FOR TESTING.
    METHODS get_any_case FOR TESTING.
    METHODS get_missing FOR TESTING.
    METHODS rels_package FOR TESTING.
    METHODS rels_resolved FOR TESTING.
    METHODS rels_none FOR TESTING.
    METHODS rels_name FOR TESTING.
    METHODS content_type_default FOR TESTING.
    METHODS word_files FOR TESTING.
    METHODS set_part FOR TESTING.
    METHODS set_missing FOR TESTING.
    METHODS add_override FOR TESTING.
    METHODS add_default FOR TESTING.
    METHODS add_twice FOR TESTING.
    METHODS add_to_empty_root FOR TESTING.
    METHODS add_rel_new FOR TESTING.
    METHODS add_rel_next FOR TESTING.
    METHODS add_rel_no_source FOR TESTING.
    METHODS remove_part FOR TESTING.
    METHODS remove_with_rels FOR TESTING.
    METHODS remove_not_allowed FOR TESTING.
    METHODS render_unchanged FOR TESTING.
    METHODS render_content_types_first FOR TESTING.
    METHODS render_unknown_part FOR TESTING.
    METHODS render_word_files FOR TESTING.
    METHODS tags FOR TESTING.
    METHODS tags_quoted FOR TESTING.
    METHODS tags_not_closed FOR TESTING.
    METHODS attr FOR TESTING.
    METHODS nodes FOR TESTING.
    METHODS nodes_of_a_piece FOR TESTING.
    METHODS prefix FOR TESTING.

ENDCLASS.


CLASS ltcl_pkg IMPLEMENTATION.

  METHOD zip.

    result = zabapdoc_cl_adoc_docx_context=>zip_pack( files ).

  ENDMETHOD.

  METHOD utf8.

    result = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( val ).

  ENDMETHOD.

  METHOD load_parts.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp9 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA temp10 LIKE LINE OF temp9.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    CLEAR temp9.
    temp10-name = `_rels/.rels`.
    temp10-content_type = c_rels.
    INSERT temp10 INTO TABLE temp9.
    temp10-name = `word/document.xml`.
    temp10-content_type = c_main.
    INSERT temp10 INTO TABLE temp9.
    cl_abap_unit_assert=>assert_equals(
        exp = temp9
        act = lo_pkg->parts( ) ).

  ENDMETHOD.

  METHOD load_no_zip.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    TRY.
        zabapdoc_cl_adoc_docx_pkg=>load( utf8( `<w:document/>` ) ).
        cl_abap_unit_assert=>fail( `no exception for bytes that are no ZIP` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*no ZIP*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD load_no_content_types.
        DATA temp11 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
        DATA temp12 LIKE LINE OF temp11.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    TRY.
        CLEAR temp11.
        temp12-name = `a.xml`.
        temp12-content = utf8( `<a/>` ).
        INSERT temp12 INTO TABLE temp11.
        zabapdoc_cl_adoc_docx_pkg=>load( zip( temp11 ) ).
        cl_abap_unit_assert=>fail( `no exception for a ZIP without [Content_Types].xml` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*[Content_Types].xml*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD get_part.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lv_xml TYPE string.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    lv_xml = lo_pkg->get_text( `word/document.xml` ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<w:t xml:space="preserve">Dear {NAME},</w:t>*` ).
    cl_abap_unit_assert=>assert_equals( act = lo_pkg->get( `word/document.xml` )
                                        exp = utf8( lv_xml ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types )
        exp = `*<Types *` ).

  ENDMETHOD.

  METHOD get_any_case.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    cl_abap_unit_assert=>assert_equals( act = lo_pkg->get( `/WORD/Document.xml` )
                                        exp = lo_pkg->get( `word/document.xml` ) ).
    cl_abap_unit_assert=>assert_true( lo_pkg->has( `Word/document.XML` ) ).
    cl_abap_unit_assert=>assert_false( lo_pkg->has( `word/styles.xml` ) ).

  ENDMETHOD.

  METHOD get_missing.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    TRY.
        lo_pkg->get( `word/styles.xml` ).
        cl_abap_unit_assert=>fail( `no exception for a part the package does not have` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*word/styles.xml*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD rels_package.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp13 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA temp14 LIKE LINE OF temp13.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    CLEAR temp13.
    temp14-id = `rId1`.
    temp14-type = c_office.
    temp14-target = `word/document.xml`.
    temp14-external = abap_false.
    temp14-part = `word/document.xml`.
    INSERT temp14 INTO TABLE temp13.
    cl_abap_unit_assert=>assert_equals(
        exp = temp13
        act = lo_pkg->rels( ) ).

  ENDMETHOD.

  METHOD rels_resolved.

    DATA lv_rels TYPE string.
    DATA temp15 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp16 LIKE LINE OF temp15.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp17 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA temp18 LIKE LINE OF temp17.
    lv_rels = `<?xml version="1.0" encoding="UTF-8"?>`
                 && `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId2" Type="urn:t:image" Target="media/a.png"/>`
                 && `<Relationship Target="../customXml/item1.xml" Type="urn:t:xml" Id="rId1"></Relationship>`
                 && `<Relationship Id="rId3" Type="urn:t:link" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/>`
                 && `<Relationship Id='rId4' Type='urn:t:abs' Target='/word/./theme/theme1.xml'/>`
                 && `</Relationships>`.
    CLEAR temp15.
    temp16-name = `[Content_Types].xml`.
    temp16-content = utf8( `<Types/>` ).
    INSERT temp16 INTO TABLE temp15.
    temp16-name = `word/document.xml`.
    temp16-content = utf8( `<w:document/>` ).
    INSERT temp16 INTO TABLE temp15.
    temp16-name = `word/_rels/document.xml.rels`.
    temp16-content = utf8( lv_rels ).
    INSERT temp16 INTO TABLE temp15.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zip( temp15 ) ).

    CLEAR temp17.
    CLEAR temp18.
    temp18-id = `rId2`.
    temp18-type = `urn:t:image`.
    temp18-target = `media/a.png`.
    temp18-part = `word/media/a.png`.
    INSERT temp18 INTO TABLE temp17.
    CLEAR temp18.
    temp18-id = `rId1`.
    temp18-type = `urn:t:xml`.
    temp18-target = `../customXml/item1.xml`.
    temp18-part = `customXml/item1.xml`.
    INSERT temp18 INTO TABLE temp17.
    CLEAR temp18.
    temp18-id = `rId3`.
    temp18-type = `urn:t:link`.
    temp18-target = `https://example.com/?a=1&b=2`.
    temp18-external = abap_true.
    INSERT temp18 INTO TABLE temp17.
    CLEAR temp18.
    temp18-id = `rId4`.
    temp18-type = `urn:t:abs`.
    temp18-target = `/word/./theme/theme1.xml`.
    temp18-part = `word/theme/theme1.xml`.
    INSERT temp18 INTO TABLE temp17.
    cl_abap_unit_assert=>assert_equals(
        exp = temp17
        act = lo_pkg->rels( `word/document.xml` ) ).

  ENDMETHOD.

  METHOD rels_none.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    cl_abap_unit_assert=>assert_initial( lo_pkg->rels( `word/document.xml` ) ).

  ENDMETHOD.

  METHOD rels_name.

    cl_abap_unit_assert=>assert_equals( exp = `_rels/.rels`
                                        act = zabapdoc_cl_adoc_docx_pkg=>rels_name( `` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `word/_rels/document.xml.rels`
                                        act = zabapdoc_cl_adoc_docx_pkg=>rels_name( `word/document.xml` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `_rels/a.xml.rels`
                                        act = zabapdoc_cl_adoc_docx_pkg=>rels_name( `a.xml` ) ).

  ENDMETHOD.

  METHOD content_type_default.

    DATA lv_types TYPE string.
    DATA temp19 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp20 LIKE LINE OF temp19.
    DATA temp11 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_zip_file-content.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp21 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA temp22 LIKE LINE OF temp21.
    lv_types = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && `<Default Extension="PNG" ContentType="image/png"/>`
                  && `<Default Extension="xml" ContentType="application/xml"/>`
                  && `<Override PartName="/Word/Document.xml" ContentType="urn:main"/>`
                  && `</Types>`.
    CLEAR temp19.
    temp20-name = `[Content_Types].xml`.
    temp20-content = utf8( lv_types ).
    INSERT temp20 INTO TABLE temp19.
    temp20-name = `word/document.xml`.
    temp20-content = utf8( `<w:document/>` ).
    INSERT temp20 INTO TABLE temp19.
    temp20-name = `word/media/`.
    CLEAR temp11.
    temp20-content = temp11.
    INSERT temp20 INTO TABLE temp19.
    temp20-name = `word/media/a.png`.
    temp20-content = utf8( `png` ).
    INSERT temp20 INTO TABLE temp19.
    temp20-name = `word/settings.xml`.
    temp20-content = utf8( `<w:settings/>` ).
    INSERT temp20 INTO TABLE temp19.
    temp20-name = `word/media/b.emf`.
    temp20-content = utf8( `emf` ).
    INSERT temp20 INTO TABLE temp19.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zip( temp19 ) ).

    CLEAR temp21.
    temp22-name = `word/document.xml`.
    temp22-content_type = `urn:main`.
    INSERT temp22 INTO TABLE temp21.
    temp22-name = `word/media/a.png`.
    temp22-content_type = `image/png`.
    INSERT temp22 INTO TABLE temp21.
    temp22-name = `word/settings.xml`.
    temp22-content_type = `application/xml`.
    INSERT temp22 INTO TABLE temp21.
    temp22-name = `word/media/b.emf`.
    temp22-content_type = ``.
    INSERT temp22 INTO TABLE temp21.
    cl_abap_unit_assert=>assert_equals(
        exp = temp21
        act = lo_pkg->parts( ) ).

  ENDMETHOD.

  METHOD word_files.

    " every document saved by Word (test/README.md) is opened - none until they are there
    DATA temp23 TYPE string_table.
    DATA lv_name LIKE LINE OF temp23.
      DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
      DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
      DATA temp1 TYPE xsdboolean.
      DATA temp2 LIKE sy-subrc.
      DATA temp3 LIKE sy-subrc.
      DATA temp4 LIKE sy-tabix.
      FIELD-SYMBOLS <temp24> LIKE LINE OF lt_rel.
      DATA temp25 LIKE sy-tabix.
    temp23 = ltcl_files=>word_names( ).
    LOOP AT temp23 INTO lv_name.
      lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>word( lv_name ) ).
      lt_rel = lo_pkg->rels( ).
      temp3 = sy-subrc.
      temp4 = sy-tabix.
      READ TABLE lt_rel WITH KEY type = c_office TRANSPORTING NO FIELDS.
      temp2 = sy-subrc.
      sy-subrc = temp3.
      sy-tabix = temp4.
      temp1 = boolc( temp2 = 0 ).
      cl_abap_unit_assert=>assert_equals( exp = abap_true
                                          act = temp1
                                          msg = |{ lv_name }: no main document| ).
      temp25 = sy-tabix.
      READ TABLE lt_rel WITH KEY type = c_office ASSIGNING <temp24>.
      sy-tabix = temp25.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      cl_abap_unit_assert=>assert_true( act = lo_pkg->has( <temp24>-part )
                                        msg = |{ lv_name }: the main document is not in the package| ).
    ENDLOOP.

  ENDMETHOD.

  METHOD with_image.

    DATA lv_types TYPE string.
    DATA lv_rels TYPE string.
    DATA lv_doc_rels TYPE string.
    DATA temp26 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp27 LIKE LINE OF temp26.
    lv_types = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                  && `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
                  && `<Default Extension="xml" ContentType="application/xml"/>`
                  && `<Override PartName="/word/document.xml" ContentType="` && c_main && `"/>`
                  && `<Override PartName="/word/media/a.png" ContentType="image/png"/>`
                  && `</Types>`.
    lv_rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="` && c_office && `" Target="word/document.xml"/>`
                 && `</Relationships>`.
    lv_doc_rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                     && `<Relationship Id="rId1" Type="urn:t:link" Target="media/a.png" TargetMode="External"/>`
                     && `<Relationship Id="rId2" Type="urn:t:image" Target="media/a.png"/>`
                     && `<Relationship Id="rId3" Type="urn:t:image" Target="/word/media/A.png"></Relationship>`
                     && `<Relationship Id="rId4" Type="urn:t:styles" Target="styles.xml"/>`
                     && `</Relationships>`.
    CLEAR temp26.
    temp27-name = `[Content_Types].xml`.
    temp27-content = utf8( lv_types ).
    INSERT temp27 INTO TABLE temp26.
    temp27-name = `_rels/.rels`.
    temp27-content = utf8( lv_rels ).
    INSERT temp27 INTO TABLE temp26.
    temp27-name = `word/document.xml`.
    temp27-content = utf8( `<w:document/>` ).
    INSERT temp27 INTO TABLE temp26.
    temp27-name = `word/_rels/document.xml.rels`.
    temp27-content = utf8( lv_doc_rels ).
    INSERT temp27 INTO TABLE temp26.
    temp27-name = `word/styles.xml`.
    temp27-content = utf8( `<w:styles/>` ).
    INSERT temp27 INTO TABLE temp26.
    temp27-name = `word/media/a.png`.
    temp27-content = utf8( `png` ).
    INSERT temp27 INTO TABLE temp26.
    result = zabapdoc_cl_adoc_docx_pkg=>load( zip( temp26 ) ).

  ENDMETHOD.

  METHOD set_part.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    lo_pkg->set( name    = `word/document.xml`
                 content = utf8( `<w:document/>` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `<w:document/>`
                                        act = lo_pkg->get_text( `word/document.xml` ) ).
    lo_pkg->set_text( name = `/Word/Document.xml`
                      text = `<w:document>ä</w:document>` ).
    cl_abap_unit_assert=>assert_equals( exp = `<w:document>ä</w:document>`
                                        act = lo_pkg->get_text( `word/document.xml` ) ).
    cl_abap_unit_assert=>assert_equals( exp = 2
                                        act = lines( lo_pkg->parts( ) ) ).

  ENDMETHOD.

  METHOD set_missing.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    TRY.
        lo_pkg->set( name    = `word/styles.xml`
                     content = utf8( `<w:styles/>` ) ).
        cl_abap_unit_assert=>fail( `no exception for a part the package does not have` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*word/styles.xml*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD add_override.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp28 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA temp29 LIKE LINE OF temp28.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    lo_pkg->add( name         = `word/media/image1.png`
                 content      = utf8( `png` )
                 content_type = `image/png` ).

    cl_abap_unit_assert=>assert_equals( exp = utf8( `png` )
                                        act = lo_pkg->get( `word/media/image1.png` ) ).
    CLEAR temp28.
    temp29-name = `_rels/.rels`.
    temp29-content_type = c_rels.
    INSERT temp29 INTO TABLE temp28.
    temp29-name = `word/document.xml`.
    temp29-content_type = c_main.
    INSERT temp29 INTO TABLE temp28.
    temp29-name = `word/media/image1.png`.
    temp29-content_type = `image/png`.
    INSERT temp29 INTO TABLE temp28.
    cl_abap_unit_assert=>assert_equals(
        exp = temp28
        act = lo_pkg->parts( ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types )
        exp = `*document.main+xml"/><Override PartName="/word/media/image1.png" ContentType="image/png"/></Types>*` ).

  ENDMETHOD.

  METHOD add_default.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lv_types TYPE xstring.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    FIELD-SYMBOLS <temp30> LIKE LINE OF lt_part.
    DATA temp31 LIKE sy-tabix.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).
    lv_types = lo_pkg->get( zabapdoc_cl_adoc_docx_pkg=>content_types ).

    lo_pkg->add( name         = `/customXml/item1.xml`
                 content      = utf8( `<a/>` )
                 content_type = `application/xml` ).

    " the Default of xml gives the type: [Content_Types].xml stays as it is
    cl_abap_unit_assert=>assert_equals( exp = lv_types
                                        act = lo_pkg->get( zabapdoc_cl_adoc_docx_pkg=>content_types ) ).
    lt_part = lo_pkg->parts( ).
    temp31 = sy-tabix.
    READ TABLE lt_part INDEX 3 ASSIGNING <temp30>.
    sy-tabix = temp31.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `customXml/item1.xml`
                                        act = <temp30>-name ).

  ENDMETHOD.

  METHOD add_twice.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    TRY.
        lo_pkg->add( name         = `Word/Document.xml`
                     content      = utf8( `<w:document/>` )
                     content_type = c_main ).
        cl_abap_unit_assert=>fail( `no exception for a part that is there` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*already*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD add_to_empty_root.

    " [Content_Types].xml and a relationships part may be written as an empty root
    DATA temp32 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp33 LIKE LINE OF temp32.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    CLEAR temp32.
    temp33-name = `[Content_Types].xml`.
    temp33-content = utf8( `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>` ).
    INSERT temp33 INTO TABLE temp32.
    temp33-name = `_rels/.rels`.
    temp33-content = utf8( `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" />` ).
    INSERT temp33 INTO TABLE temp32.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zip( temp32 ) ).

    lo_pkg->add( name         = `word/document.xml`
                 content      = utf8( `<a/>` )
                 content_type = c_main ).
    lo_pkg->add_rel( part   = ``
                     type   = c_office
                     target = `word/document.xml` ).

    cl_abap_unit_assert=>assert_equals(
        exp = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
           && `<Override PartName="/word/document.xml" ContentType="` && c_main && `"/></Types>`
        act = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types ) ).
    cl_abap_unit_assert=>assert_equals(
        exp = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" >`
           && `<Relationship Id="rId1" Type="` && c_office && `" Target="word/document.xml"/></Relationships>`
        act = lo_pkg->get_text( `_rels/.rels` ) ).

  ENDMETHOD.

  METHOD add_rel_new.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp34 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA temp35 LIKE LINE OF temp34.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA temp36 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_s_part.
    FIELD-SYMBOLS <temp12> LIKE LINE OF lt_part.
    DATA temp13 LIKE sy-tabix.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    cl_abap_unit_assert=>assert_equals( exp = `rId1`
                                        act = lo_pkg->add_rel( part   = `word/document.xml`
                                                               type   = `urn:t:image`
                                                               target = `media/image1.png` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `rId2`
                                        act = lo_pkg->add_rel( part     = `word/document.xml`
                                                               type     = `urn:t:link`
                                                               target   = `https://example.com/?a=1&b=2`
                                                               external = abap_true ) ).

    CLEAR temp34.
    CLEAR temp35.
    temp35-id = `rId1`.
    temp35-type = `urn:t:image`.
    temp35-target = `media/image1.png`.
    temp35-part = `word/media/image1.png`.
    INSERT temp35 INTO TABLE temp34.
    CLEAR temp35.
    temp35-id = `rId2`.
    temp35-type = `urn:t:link`.
    temp35-target = `https://example.com/?a=1&b=2`.
    temp35-external = abap_true.
    INSERT temp35 INTO TABLE temp34.
    cl_abap_unit_assert=>assert_equals(
        exp = temp34
        act = lo_pkg->rels( `word/document.xml` ) ).
    lt_part = lo_pkg->parts( ).
    CLEAR temp36.
    temp36-name = `word/_rels/document.xml.rels`.
    temp36-content_type = c_rels.
    temp13 = sy-tabix.
    READ TABLE lt_part INDEX 3 ASSIGNING <temp12>.
    sy-tabix = temp13.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals(
        exp = temp36
        act = <temp12> ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `word/_rels/document.xml.rels` )
        exp = `*Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/></Relationships>` ).

  ENDMETHOD.

  METHOD add_rel_next.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    FIELD-SYMBOLS <temp37> LIKE LINE OF lt_rel.
    DATA temp38 LIKE sy-tabix.
    lo_pkg = with_image( ).

    cl_abap_unit_assert=>assert_equals( exp = `rId2`
                                        act = lo_pkg->add_rel( part   = ``
                                                               type   = `urn:t:core`
                                                               target = `docProps/core.xml` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `rId5`
                                        act = lo_pkg->add_rel( part   = `word/document.xml`
                                                               type   = `urn:t:image`
                                                               target = `media/b.png` ) ).
    lt_rel = lo_pkg->rels( ).
    temp38 = sy-tabix.
    READ TABLE lt_rel INDEX 2 ASSIGNING <temp37>.
    sy-tabix = temp38.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `docProps/core.xml`
                                        act = <temp37>-part ).

  ENDMETHOD.

  METHOD add_rel_no_source.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).

    TRY.
        lo_pkg->add_rel( part   = `word/styles.xml`
                         type   = `urn:t:image`
                         target = `media/image1.png` ).
        cl_abap_unit_assert=>fail( `no exception for a source the package does not have` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*word/styles.xml*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD remove_part.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp39 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA temp40 LIKE LINE OF temp39.
    lo_pkg = with_image( ).

    lo_pkg->remove( `word/media/a.png` ).

    cl_abap_unit_assert=>assert_false( lo_pkg->has( `word/media/a.png` ) ).
    " the relationships that target it went, the external one with the same target stayed
    CLEAR temp39.
    CLEAR temp40.
    temp40-id = `rId1`.
    temp40-type = `urn:t:link`.
    temp40-target = `media/a.png`.
    temp40-external = abap_true.
    INSERT temp40 INTO TABLE temp39.
    CLEAR temp40.
    temp40-id = `rId4`.
    temp40-type = `urn:t:styles`.
    temp40-target = `styles.xml`.
    temp40-part = `word/styles.xml`.
    INSERT temp40 INTO TABLE temp39.
    cl_abap_unit_assert=>assert_equals(
        exp = temp39
        act = lo_pkg->rels( `word/document.xml` ) ).
    cl_abap_unit_assert=>assert_equals(
        exp = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
           && `<Relationship Id="rId1" Type="urn:t:link" Target="media/a.png" TargetMode="External"/>`
           && `<Relationship Id="rId4" Type="urn:t:styles" Target="styles.xml"/>`
           && `</Relationships>`
        act = lo_pkg->get_text( `word/_rels/document.xml.rels` ) ).
    cl_abap_unit_assert=>assert_char_np( act = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types )
                                         exp = `*a.png*` ).

  ENDMETHOD.

  METHOD remove_with_rels.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp41 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA temp42 LIKE LINE OF temp41.
    lo_pkg = with_image( ).

    lo_pkg->remove( `word/document.xml` ).

    CLEAR temp41.
    temp42-name = `_rels/.rels`.
    temp42-content_type = c_rels.
    INSERT temp42 INTO TABLE temp41.
    temp42-name = `word/styles.xml`.
    temp42-content_type = `application/xml`.
    INSERT temp42 INTO TABLE temp41.
    temp42-name = `word/media/a.png`.
    temp42-content_type = `image/png`.
    INSERT temp42 INTO TABLE temp41.
    cl_abap_unit_assert=>assert_equals(
        exp = temp41
        act = lo_pkg->parts( ) ).
    cl_abap_unit_assert=>assert_initial( lo_pkg->rels( ) ).

  ENDMETHOD.

  METHOD remove_not_allowed.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lo_pkg = with_image( ).

    TRY.
        lo_pkg->remove( zabapdoc_cl_adoc_docx_pkg=>content_types ).
        cl_abap_unit_assert=>fail( `no exception for [Content_Types].xml` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*cannot be removed*` ).
    ENDTRY.
    TRY.
        lo_pkg->remove( `word/numbering.xml` ).
        cl_abap_unit_assert=>fail( `no exception for a part the package does not have` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*word/numbering.xml*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD assert_same_parts.
    DATA temp43 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA ls_part LIKE LINE OF temp43.

    cl_abap_unit_assert=>assert_equals( exp = expected->parts( )
                                        act = actual->parts( )
                                        msg = msg ).
    cl_abap_unit_assert=>assert_equals( exp = expected->get( zabapdoc_cl_adoc_docx_pkg=>content_types )
                                        act = actual->get( zabapdoc_cl_adoc_docx_pkg=>content_types )
                                        msg = msg ).
    temp43 = expected->parts( ).
    LOOP AT temp43 INTO ls_part.
      cl_abap_unit_assert=>assert_equals( exp = expected->get( ls_part-name )
                                          act = actual->get( ls_part-name )
                                          msg = |{ msg } { ls_part-name }| ).
    ENDLOOP.

  ENDMETHOD.

  METHOD render_unchanged.

    DATA temp14 TYPE string_table.
    DATA temp44 LIKE temp14.
    DATA lv_name LIKE LINE OF temp44.
      DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    CLEAR temp14.
    INSERT `placeholder` INTO TABLE temp14.
    INSERT `split` INTO TABLE temp14.
    INSERT `table-row` INTO TABLE temp14.
    temp44 = temp14.
    LOOP AT temp44 INTO lv_name.
      lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( lv_name ) ).
      assert_same_parts( expected = lo_pkg
                         actual   = zabapdoc_cl_adoc_docx_pkg=>load( lo_pkg->render( ) )
                         msg      = lv_name ).
    ENDLOOP.

  ENDMETHOD.

  METHOD render_content_types_first.

    " the test file has its parts in another order: _rels/.rels comes first
    DATA temp45 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp46 LIKE LINE OF temp45.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lv_zip TYPE xstring.
    DATA lv_first TYPE xstring.
    DATA lt_file TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    FIELD-SYMBOLS <temp47> LIKE LINE OF lt_file.
    DATA temp48 LIKE sy-tabix.
    FIELD-SYMBOLS <temp49> LIKE LINE OF lt_file.
    DATA temp50 LIKE sy-tabix.
    CLEAR temp45.
    temp46-name = `_rels/.rels`.
    temp46-content = utf8( `<Relationships/>` ).
    INSERT temp46 INTO TABLE temp45.
    temp46-name = `[Content_Types].xml`.
    temp46-content = utf8( `<Types/>` ).
    INSERT temp46 INTO TABLE temp45.
    temp46-name = `word/document.xml`.
    temp46-content = utf8( `<w:document/>` ).
    INSERT temp46 INTO TABLE temp45.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( zip( temp45 ) ).

    lv_zip = lo_pkg->render( ).

    " the name of the first local file header, at byte 30
    lv_first = lv_zip+30(19).
    cl_abap_unit_assert=>assert_equals( exp = utf8( zabapdoc_cl_adoc_docx_pkg=>content_types )
                                        act = lv_first ).
    lt_file = zabapdoc_cl_adoc_docx_context=>zip_unpack( lv_zip ).
    temp48 = sy-tabix.
    READ TABLE lt_file INDEX 2 ASSIGNING <temp47>.
    sy-tabix = temp48.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `_rels/.rels`
                                        act = <temp47>-name ).
    temp50 = sy-tabix.
    READ TABLE lt_file INDEX 3 ASSIGNING <temp49>.
    sy-tabix = temp50.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `word/document.xml`
                                        act = <temp49>-name ).

  ENDMETHOD.

  METHOD render_unknown_part.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp51 TYPE xstring.
    DATA lv_unknown LIKE temp51.
    DATA lo_first TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lo_second TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp52 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA ls_part LIKE LINE OF temp52.
    lo_pkg = with_image( ).
    " bytes that are no UTF-8 and no XML
    temp51 = `00FFFE80C3283C3E0D0A`.
    lv_unknown = temp51.
    lo_pkg->add( name         = `custom/unknown.bin`
                 content      = lv_unknown
                 content_type = `application/octet-stream` ).
    lo_first = zabapdoc_cl_adoc_docx_pkg=>load( lo_pkg->render( ) ).

    " a change elsewhere: the unknown part and every other one keep their bytes
    lo_first->set_text( name = `word/document.xml`
                        text = `<w:document><w:body/></w:document>` ).
    lo_first->add_rel( part   = `word/document.xml`
                       type   = `urn:t:header`
                       target = `header1.xml` ).
    lo_second = zabapdoc_cl_adoc_docx_pkg=>load( lo_first->render( ) ).

    cl_abap_unit_assert=>assert_equals( exp = lv_unknown
                                        act = lo_second->get( `custom/unknown.bin` ) ).
    temp52 = lo_pkg->parts( ).
    LOOP AT temp52 INTO ls_part
         WHERE name <> `word/document.xml` AND name <> `word/_rels/document.xml.rels`.
      cl_abap_unit_assert=>assert_equals( exp = lo_pkg->get( ls_part-name )
                                          act = lo_second->get( ls_part-name )
                                          msg = ls_part-name ).
    ENDLOOP.
    cl_abap_unit_assert=>assert_equals( exp = `<w:document><w:body/></w:document>`
                                        act = lo_second->get_text( `word/document.xml` ) ).

  ENDMETHOD.

  METHOD render_word_files.

    " every document saved by Word comes back with the same parts and bytes
    DATA temp53 TYPE string_table.
    DATA lv_name LIKE LINE OF temp53.
      DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    temp53 = ltcl_files=>word_names( ).
    LOOP AT temp53 INTO lv_name.
      lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>word( lv_name ) ).
      assert_same_parts( expected = lo_pkg
                         actual   = zabapdoc_cl_adoc_docx_pkg=>load( lo_pkg->render( ) )
                         msg      = lv_name ).
    ENDLOOP.

  ENDMETHOD.

  METHOD tags.

    DATA lv_xml TYPE string.
    DATA temp54 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA temp55 LIKE LINE OF temp54.
    lv_xml = `<?xml version="1.0"?><!-- a <b> --><a x="1"><b/>text<![CDATA[<c>]]></a>`.

    CLEAR temp54.
    CLEAR temp55.
    temp55-offset = 0.
    temp55-length = 21.
    temp55-kind = `other`.
    INSERT temp55 INTO TABLE temp54.
    CLEAR temp55.
    temp55-offset = 21.
    temp55-length = 14.
    temp55-kind = `other`.
    INSERT temp55 INTO TABLE temp54.
    CLEAR temp55.
    temp55-offset = 35.
    temp55-length = 9.
    temp55-kind = `open`.
    temp55-name = `a`.
    INSERT temp55 INTO TABLE temp54.
    CLEAR temp55.
    temp55-offset = 44.
    temp55-length = 4.
    temp55-kind = `empty`.
    temp55-name = `b`.
    INSERT temp55 INTO TABLE temp54.
    CLEAR temp55.
    temp55-offset = 52.
    temp55-length = 15.
    temp55-kind = `other`.
    INSERT temp55 INTO TABLE temp54.
    CLEAR temp55.
    temp55-offset = 67.
    temp55-length = 4.
    temp55-kind = `close`.
    temp55-name = `a`.
    INSERT temp55 INTO TABLE temp54.
    cl_abap_unit_assert=>assert_equals(
        exp = temp54
        act = zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ) ).

  ENDMETHOD.

  METHOD tags_quoted.

    DATA lv_xml TYPE string.
    DATA temp56 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_tag.
    DATA temp57 LIKE LINE OF temp56.
    lv_xml = |<w:p a=">" b='/>'\n c="x"><w:r\t/></w:p >|.

    CLEAR temp56.
    temp57-offset = 0.
    temp57-length = 25.
    temp57-kind = `open`.
    temp57-name = `w:p`.
    INSERT temp57 INTO TABLE temp56.
    temp57-offset = 25.
    temp57-length = 7.
    temp57-kind = `empty`.
    temp57-name = `w:r`.
    INSERT temp57 INTO TABLE temp56.
    temp57-offset = 32.
    temp57-length = 7.
    temp57-kind = `close`.
    temp57-name = `w:p`.
    INSERT temp57 INTO TABLE temp56.
    cl_abap_unit_assert=>assert_equals(
        exp = temp56
        act = zabapdoc_cl_adoc_docx_pkg=>xml_tags( lv_xml ) ).

  ENDMETHOD.

  METHOD tags_not_closed.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.

    TRY.
        zabapdoc_cl_adoc_docx_pkg=>xml_tags( `<a><b x="1"` ).
        cl_abap_unit_assert=>fail( `no exception for a tag that is not closed` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*not closed*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD nodes.

    " 1 <a>, 2 <b/>, 3 <c>, 4 </c>, 5 </a>
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.
    FIELD-SYMBOLS <temp58> LIKE LINE OF lt_node.
    DATA temp59 LIKE sy-tabix.
    FIELD-SYMBOLS <temp60> LIKE LINE OF lt_node.
    DATA temp61 LIKE sy-tabix.
    FIELD-SYMBOLS <temp62> LIKE LINE OF lt_node.
    DATA temp63 LIKE sy-tabix.
    FIELD-SYMBOLS <temp64> LIKE LINE OF lt_node.
    DATA temp65 LIKE sy-tabix.
    FIELD-SYMBOLS <temp66> LIKE LINE OF lt_node.
    DATA temp67 LIKE sy-tabix.
    FIELD-SYMBOLS <temp68> LIKE LINE OF lt_node.
    DATA temp69 LIKE sy-tabix.
    lt_node = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( `<a><b/><c>x</c></a>` ).

    cl_abap_unit_assert=>assert_equals( exp = 5
                                        act = lines( lt_node ) ).
    temp59 = sy-tabix.
    READ TABLE lt_node INDEX 1 ASSIGNING <temp58>.
    sy-tabix = temp59.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 5
                                        act = <temp58>-match ).
    temp61 = sy-tabix.
    READ TABLE lt_node INDEX 5 ASSIGNING <temp60>.
    sy-tabix = temp61.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = <temp60>-match ).
    temp63 = sy-tabix.
    READ TABLE lt_node INDEX 3 ASSIGNING <temp62>.
    sy-tabix = temp63.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 4
                                        act = <temp62>-match ).
    temp65 = sy-tabix.
    READ TABLE lt_node INDEX 2 ASSIGNING <temp64>.
    sy-tabix = temp65.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = <temp64>-parent ).
    temp67 = sy-tabix.
    READ TABLE lt_node INDEX 4 ASSIGNING <temp66>.
    sy-tabix = temp67.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = <temp66>-parent ).
    temp69 = sy-tabix.
    READ TABLE lt_node INDEX 1 ASSIGNING <temp68>.
    sy-tabix = temp69.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 0
                                        act = <temp68>-parent ).

  ENDMETHOD.

  METHOD nodes_of_a_piece.

    " a piece of a document: the close tags of what is open before it have no match
    DATA lt_node TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_node.
    FIELD-SYMBOLS <temp70> LIKE LINE OF lt_node.
    DATA temp71 LIKE sy-tabix.
    FIELD-SYMBOLS <temp72> LIKE LINE OF lt_node.
    DATA temp73 LIKE sy-tabix.
    FIELD-SYMBOLS <temp74> LIKE LINE OF lt_node.
    DATA temp75 LIKE sy-tabix.
    FIELD-SYMBOLS <temp76> LIKE LINE OF lt_node.
    DATA temp77 LIKE sy-tabix.
    lt_node = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( `x</t></r><r><t>y</t></r></p>` ).

    temp71 = sy-tabix.
    READ TABLE lt_node INDEX 1 ASSIGNING <temp70>.
    sy-tabix = temp71.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 0
                                        act = <temp70>-match ).
    temp73 = sy-tabix.
    READ TABLE lt_node INDEX 3 ASSIGNING <temp72>.
    sy-tabix = temp73.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 6
                                        act = <temp72>-match ).
    temp75 = sy-tabix.
    READ TABLE lt_node INDEX 4 ASSIGNING <temp74>.
    sy-tabix = temp75.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = <temp74>-parent ).
    temp77 = sy-tabix.
    READ TABLE lt_node INDEX 7 ASSIGNING <temp76>.
    sy-tabix = temp77.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = 0
                                        act = <temp76>-match ).

  ENDMETHOD.

  METHOD prefix.

    DATA lv_ns TYPE string.
    lv_ns = `urn:example:main`.

    cl_abap_unit_assert=>assert_equals(
        exp = `x:`
        act = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = |<?xml version="1.0"?><x:a xmlns:y="urn:y" xmlns:x="{ lv_ns }"/>|
                                                      namespace = lv_ns ) ).
    cl_abap_unit_assert=>assert_equals(
        exp = ``
        act = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = |<a xmlns="{ lv_ns }"><b/></a>|
                                                      namespace = lv_ns
                                                      fallback  = `w:` ) ).
    cl_abap_unit_assert=>assert_equals(
        exp = `w:`
        act = zabapdoc_cl_adoc_docx_pkg=>xml_prefix( xml       = `<w:p><w:r/></w:p>`
                                                      namespace = lv_ns
                                                      fallback  = `w:` ) ).

  ENDMETHOD.

  METHOD attr.

    DATA lv_tag TYPE string.
    lv_tag = |<w:t xml:space = "preserve" w:val='a &amp; "b"'\nId="x&lt;y"/>|.

    cl_abap_unit_assert=>assert_equals( exp = `preserve`
                                        act = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                                    name = `xml:space` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `a & "b"`
                                        act = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                                    name = `w:val` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `x<y`
                                        act = zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                                    name = `Id` ) ).
    cl_abap_unit_assert=>assert_initial( zabapdoc_cl_adoc_docx_pkg=>xml_attr( tag  = lv_tag
                                                                               name = `val` ) ).

  ENDMETHOD.

ENDCLASS.

CLASS ltcl_media DEFINITION FINAL FOR TESTING DURATION SHORT RISK LEVEL HARMLESS.
  PRIVATE SECTION.
    METHODS media FOR TESTING.
ENDCLASS.
CLASS ltcl_media IMPLEMENTATION.
  METHOD media.
    DATA pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp78 TYPE xstring.
    DATA raw LIKE temp78.
    DATA id TYPE string.
    DATA xml TYPE string.
    DATA removed TYPE string_table.
    pkg = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx=>create( )->render( ) ).
    temp78 = '89504E47'.
    raw = temp78.
    pkg->add( name = `word/media/lost.png` content = raw content_type = `image/png` ).
    pkg->add( name = `word/media/live.png` content = raw content_type = `image/png` ).
    id = pkg->add_rel( part = `word/document.xml` type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-image target = `media/live.png` ).
    xml = pkg->get_text( `word/document.xml` ).
    pkg->set_text( name = `word/document.xml` text = xml && |<!-- { id } -->| ).
    removed = pkg->prune_media( ).
    cl_abap_unit_assert=>assert_equals( act = lines( removed ) exp = 1 ).
    cl_abap_unit_assert=>assert_true( pkg->has( `word/media/live.png` ) ).
    cl_abap_unit_assert=>assert_false( pkg->has( `word/media/lost.png` ) ).
  ENDMETHOD.
ENDCLASS.
