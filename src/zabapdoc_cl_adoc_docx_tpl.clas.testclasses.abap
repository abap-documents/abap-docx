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


"! The data of the tests
CLASS ltcl_data DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    TYPES:
      BEGIN OF ty_s_customer,
        name TYPE string,
        city TYPE string,
      END OF ty_s_customer,
      BEGIN OF ty_s_item,
        posnr TYPE n LENGTH 6,
        matnr TYPE string,
        menge TYPE i,
      END OF ty_s_item,
      ty_t_item TYPE STANDARD TABLE OF ty_s_item WITH DEFAULT KEY,
      BEGIN OF ty_s_order,
        number  TYPE string,
        name    TYPE string,
        t_items TYPE ty_t_item,
        t_none  TYPE ty_t_item,
      END OF ty_s_order,
      BEGIN OF ty_s_serial,
        sernr TYPE string,
      END OF ty_s_serial,
      ty_t_serial TYPE STANDARD TABLE OF ty_s_serial WITH DEFAULT KEY,
      BEGIN OF ty_s_line,
        matnr     TYPE string,
        t_serials TYPE ty_t_serial,
      END OF ty_s_line,
      ty_t_line TYPE STANDARD TABLE OF ty_s_line WITH DEFAULT KEY,
      BEGIN OF ty_s_delivery,
        name    TYPE string,
        t_items TYPE ty_t_line,
      END OF ty_s_delivery,
      BEGIN OF ty_s_picture,
        matnr TYPE string,
        image TYPE xstring,
      END OF ty_s_picture,
      ty_t_picture TYPE STANDARD TABLE OF ty_s_picture WITH DEFAULT KEY,
      BEGIN OF ty_s_images,
        logo    TYPE xstring,
        t_items TYPE ty_t_picture,
      END OF ty_s_images,
      BEGIN OF ty_s_all,
        number   TYPE string,
        name     TYPE string,
        note     TYPE string,
        address  TYPE string,
        customer TYPE ty_s_customer,
        t_items  TYPE ty_t_item,
      END OF ty_s_all,
      BEGIN OF ty_s_values,
        number   TYPE n LENGTH 10,
        name     TYPE string,
        note     TYPE string,
        address  TYPE string,
        customer TYPE ty_s_customer,
      END OF ty_s_values.

    TYPES:
      BEGIN OF ty_s_formats,
        date  TYPE d,
        time  TYPE t,
        text  TYPE string,
        datum TYPE c LENGTH 8,
        netwr TYPE p LENGTH 15 DECIMALS 2,
        waers TYPE c LENGTH 5,
        menge TYPE p LENGTH 13 DECIMALS 3,
        meins TYPE c LENGTH 3,
        rate  TYPE p LENGTH 8 DECIMALS 4,
      END OF ty_s_formats.

    "! The data of values.docx
    CLASS-METHODS values
      RETURNING
        VALUE(result) TYPE ty_s_values.

    "! A JPEG of 8 x 8 pixels, made for the tests
    CLASS-METHODS jpeg
      RETURNING
        VALUE(result) TYPE xstring.

    "! A PNG of 6 x 3 pixels, made for the tests
    CLASS-METHODS png
      RETURNING
        VALUE(result) TYPE xstring.

    "! The data of image.docx: a JPEG as logo, three items - a PNG, none, a JPEG
    CLASS-METHODS images
      RETURNING
        VALUE(result) TYPE ty_s_images.

    "! Data for every template of test/word/ that has a counterpart written by hand
    CLASS-METHODS all
      RETURNING
        VALUE(result) TYPE ty_s_all.

    "! A delivery of three items with their serial numbers - the second has none
    CLASS-METHODS delivery
      RETURNING
        VALUE(result) TYPE ty_s_delivery.

    "! An order of two items, with an empty table T_NONE
    CLASS-METHODS order
      RETURNING
        VALUE(result) TYPE ty_s_order.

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

  METHOD png.

    DATA lv_hex TYPE string.
    lv_hex = `89504E470D0A1A0A0000000D49484452000000060000000308020000003F63E9AC000000144944415478DA63145960C3800A`.
    lv_hex = lv_hex && `98183000162100344C00F661E5AE260000000049454E44AE426082`.
    result = lv_hex.

  ENDMETHOD.

  METHOD images.
    DATA temp1 TYPE ltcl_data=>ty_t_picture.
    DATA temp2 LIKE LINE OF temp1.

    CLEAR result.
    result-logo = jpeg( ).
    CLEAR temp1.
    CLEAR temp2.
    temp2-matnr = `A-100`.
    temp2-image = png( ).
    INSERT temp2 INTO TABLE temp1.
    CLEAR temp2.
    temp2-matnr = `B-200`.
    INSERT temp2 INTO TABLE temp1.
    CLEAR temp2.
    temp2-matnr = `C-300`.
    temp2-image = jpeg( ).
    INSERT temp2 INTO TABLE temp1.
    result-t_items = temp1.

  ENDMETHOD.

  METHOD delivery.
    DATA temp3 TYPE ltcl_data=>ty_t_line.
    DATA temp4 LIKE LINE OF temp3.
    DATA temp1 TYPE ltcl_data=>ty_t_serial.
    DATA temp2 LIKE LINE OF temp1.
    DATA temp5 TYPE ltcl_data=>ty_t_serial.
    DATA temp6 LIKE LINE OF temp5.

    CLEAR result.
    result-name = `Example AG`.
    CLEAR temp3.
    CLEAR temp4.
    temp4-matnr = `A-100`.
    CLEAR temp1.
    temp2-sernr = `S1`.
    INSERT temp2 INTO TABLE temp1.
    temp2-sernr = `S2`.
    INSERT temp2 INTO TABLE temp1.
    temp4-t_serials = temp1.
    INSERT temp4 INTO TABLE temp3.
    CLEAR temp4.
    temp4-matnr = `B-200`.
    INSERT temp4 INTO TABLE temp3.
    CLEAR temp4.
    temp4-matnr = `C-300`.
    CLEAR temp5.
    temp6-sernr = `S3`.
    INSERT temp6 INTO TABLE temp5.
    temp4-t_serials = temp5.
    INSERT temp4 INTO TABLE temp3.
    result-t_items = temp3.

  ENDMETHOD.

  METHOD all.

    DATA ls_values TYPE ltcl_data=>ty_s_values.
    ls_values = values( ).
    CLEAR result.
    result-number = ls_values-number.
    result-name = ls_values-name.
    result-note = ls_values-note.
    result-address = ls_values-address.
    result-customer = ls_values-customer.
    result-t_items = order( )-t_items.

  ENDMETHOD.

  METHOD order.
    DATA temp5 TYPE ltcl_data=>ty_t_item.
    DATA temp6 LIKE LINE OF temp5.

    CLEAR result.
    result-number = `DN-2027-001`.
    result-name = `ACME GmbH`.
    CLEAR temp5.
    temp6-posnr = `000010`.
    temp6-matnr = `A-100`.
    temp6-menge = 3.
    INSERT temp6 INTO TABLE temp5.
    temp6-posnr = `000020`.
    temp6-matnr = `B-200`.
    temp6-menge = 7.
    INSERT temp6 INTO TABLE temp5.
    result-t_items = temp5.

  ENDMETHOD.

  METHOD formats.

    CLEAR result.
    result-date = `20261216`.
    result-time = `143005`.
    result-text = `no date`.
    result-datum = `20270101`.
    result-netwr = `1234.50`.
    result-waers = `EUR`.
    result-menge = `12.5`.
    result-meins = `KG`.
    result-rate = `19.5`.

  ENDMETHOD.

  METHOD template.

    DATA lv_types TYPE string.
    DATA lv_rels TYPE string.
    DATA lv_document TYPE string.
    DATA temp1 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
    DATA temp2 LIKE LINE OF temp1.
    lv_types = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                  && `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
                  && `<Default Extension="xml" ContentType="application/xml"/>`
                  && `<Override PartName="/word/document.xml"`
                  && ` ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`
                  && `</Types>`.
    lv_rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                 && `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    lv_document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
                     && `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`
                     && ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
                     && ` xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"`
                     && ` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
                     && ` xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>`
                     && body
                     && `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`.
    CLEAR temp1.
    temp2-name = `[Content_Types].xml`.
    temp2-content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_types ).
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `_rels/.rels`.
    temp2-content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_rels ).
    INSERT temp2 INTO TABLE temp1.
    temp2-name = `word/document.xml`.
    temp2-content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_document ).
    INSERT temp2 INTO TABLE temp1.
    result = zabapdoc_cl_adoc_docx_context=>zip_pack( temp1 ).

  ENDMETHOD.

  METHOD body.

    result = substring_before( val = substring_after( val = zabapdoc_cl_adoc_docx_pkg=>load( docx )->get_text( `word/document.xml` )
                                                      sub = `<w:body>` )
                               sub = `<w:sectPr>` ).

  ENDMETHOD.

  METHOD values.

    CLEAR result.
    result-number = `0000004711`.
    result-name = `ACME GmbH`.
    result-note = `Terms & conditions <apply>`.
    result-address = |Main Street 1\nExample Town|.
    CLEAR result-customer.
    result-customer-name = `Example AG`.
    result-customer-city = `Example Town`.

  ENDMETHOD.

ENDCLASS.


"! An object whose public attributes are the data
CLASS ltcl_order DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    DATA name TYPE string READ-ONLY.
    DATA number TYPE i READ-ONLY.

    METHODS constructor.

  PRIVATE SECTION.

    DATA note TYPE string VALUE `private`.

ENDCLASS.


CLASS ltcl_order IMPLEMENTATION.

  METHOD constructor.

    name = `ACME GmbH`.
    number = 4711.
    " the private attribute is set, so that a template could show it
    note = `not to be shown`.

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
    METHODS strict_document FOR TESTING.
    METHODS template_becomes_document FOR TESTING.
    METHODS tab_in_a_value FOR TESTING.
    METHODS bound_content_control FOR TESTING.
    METHODS missing_listed FOR TESTING.
    METHODS nothing_missing FOR TESTING.

ENDCLASS.


CLASS ltcl_values IMPLEMENTATION.

  METHOD filled.

    result = zabapdoc_cl_adoc_docx_pkg=>load(
                 zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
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

    DATA lo_order TYPE REF TO ltcl_order.
    DATA lv_xml TYPE string.
    CREATE OBJECT lo_order TYPE ltcl_order.
    lv_xml = zabapdoc_cl_adoc_docx_pkg=>load(
                       zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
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

    DATA lv_template TYPE xstring.
    DATA lo_template TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp3 TYPE ty_s_other.
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA temp4 TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    DATA ls_part LIKE LINE OF temp4.
    lv_template = ltcl_files=>docx( `values` ).
    lo_template = zabapdoc_cl_adoc_docx_pkg=>load( lv_template ).
    CLEAR temp3.
    temp3-other = `x`.
    lo_filled = zabapdoc_cl_adoc_docx_pkg=>load(
                          zabapdoc_cl_adoc_docx_tpl=>fill( template = lv_template
                                                           data     = temp3 )->document( ) ).

    " nothing to put in: every part as it was
    temp4 = lo_template->parts( ).
    LOOP AT temp4 INTO ls_part.
      cl_abap_unit_assert=>assert_equals( exp = lo_template->get( ls_part-name )
                                          act = lo_filled->get( ls_part-name )
                                          msg = ls_part-name ).
    ENDLOOP.

  ENDMETHOD.

  METHOD split_placeholder.

    DATA lv_xml TYPE string.
    lv_xml = zabapdoc_cl_adoc_docx_pkg=>load(
                       zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `split` )
                                                        data     = ltcl_data=>values( ) )->document( ) )->get_text( `word/document.xml` ).

    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Dear ACME GmbH</w:t>*` ).

  ENDMETHOD.

  METHOD missing_listed.

    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp7 TYPE REF TO ltcl_order.
    DATA temp5 TYPE string_table.
    CREATE OBJECT temp7 TYPE ltcl_order.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                       data     = temp7 ).

    " once each, in the order of the text; NOTE is private to the object
    CLEAR temp5.
    INSERT `{CUSTOMER-NAME}` INTO TABLE temp5.
    INSERT `{NOTE}` INTO TABLE temp5.
    INSERT `{ADDRESS}` INTO TABLE temp5.
    cl_abap_unit_assert=>assert_equals( exp = temp5
                                        act = lo_filled->missing( ) ).

  ENDMETHOD.

  METHOD nothing_missing.

    cl_abap_unit_assert=>assert_initial( zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `values` )
                                                                          data     = ltcl_data=>values( ) )->missing( ) ).

  ENDMETHOD.

  METHOD no_main_document.

    DATA lv_ct TYPE xstring.
        DATA temp7 TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.
        DATA temp8 LIKE LINE OF temp7.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lv_ct = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( `<Types/>` ).
    TRY.
        CLEAR temp7.
        temp8-name = `[Content_Types].xml`.
        temp8-content = lv_ct.
        INSERT temp8 INTO TABLE temp7.
        zabapdoc_cl_adoc_docx_tpl=>fill( template = zabapdoc_cl_adoc_docx_context=>zip_pack( temp7 )
                                         data     = ltcl_data=>values( ) ).
        cl_abap_unit_assert=>fail( `no exception for a package without a main document` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*main document*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD strict_document.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lv_docx TYPE xstring.
        DATA lx TYPE REF TO zabapdoc_cx_adoc_docx_error.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_data=>template( `<w:p/>` ) ).
    lo_pkg->set_text( name = `_rels/.rels`
                      text = replace( val  = lo_pkg->get_text( `_rels/.rels` )
                                      sub  = `http://schemas.openxmlformats.org/officeDocument/2006/`
                                      with = `http://purl.oclc.org/ooxml/officeDocument/` ) ).
    lv_docx = lo_pkg->render( ).
    TRY.
        zabapdoc_cl_adoc_docx_tpl=>fill( template = lv_docx
                                         data     = ltcl_data=>values( ) ).
        cl_abap_unit_assert=>fail( `no exception for a strict document` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*Strict*` ).
    ENDTRY.
    TRY.
        zabapdoc_cl_adoc_docx_reader=>load( lv_docx ).
        cl_abap_unit_assert=>fail( `no exception for a strict document` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO lx.
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*Strict*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD template_becomes_document.

    " DOTX and DOTM: the content type of the main document says template
    DATA lc_document TYPE string.
    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lv_types TYPE string.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    FIELD-SYMBOLS <temp9> LIKE LINE OF lt_part.
    DATA temp10 LIKE sy-tabix.
    FIELD-SYMBOLS <temp11> LIKE LINE OF lt_part.
    DATA temp12 LIKE sy-tabix.
    lc_document = `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`.
    lo_pkg = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_data=>template( `<w:p><w:r><w:t>{NAME}</w:t></w:r></w:p>` ) ).
    lv_types = lo_pkg->get_text( zabapdoc_cl_adoc_docx_pkg=>content_types ).
    lo_pkg->set_text( name = zabapdoc_cl_adoc_docx_pkg=>content_types
                      text = replace( val  = lv_types
                                      sub  = lc_document
                                      with = `application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml` ) ).
    lt_part = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx_tpl=>fill( template = lo_pkg->render( )
                                                                                      data     = ltcl_data=>values( ) )->document( ) )->parts( ).
    temp10 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/document.xml` ASSIGNING <temp9>.
    sy-tabix = temp10.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = lc_document
                                        act = <temp9>-content_type ).

    lo_pkg->set_text( name = zabapdoc_cl_adoc_docx_pkg=>content_types
                      text = replace( val  = lv_types
                                      sub  = lc_document
                                      with = `application/vnd.ms-word.template.macroEnabledTemplate.main+xml` ) ).
    lt_part = zabapdoc_cl_adoc_docx_pkg=>load( zabapdoc_cl_adoc_docx_tpl=>fill( template = lo_pkg->render( )
                                                                                data     = ltcl_data=>values( ) )->document( ) )->parts( ).
    temp12 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/document.xml` ASSIGNING <temp11>.
    sy-tabix = temp12.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `application/vnd.ms-word.document.macroEnabled.main+xml`
                                        act = <temp11>-content_type ).

  ENDMETHOD.

  METHOD tab_in_a_value.

    DATA ls_values TYPE ltcl_data=>ty_s_values.
    ls_values = ltcl_data=>values( ).
    ls_values-name = |a\tb|.
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">a</w:t><w:tab/><w:t xml:space="preserve">b</w:t></w:r></w:p>`
        act = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( `<w:p><w:r><w:t>{NAME}</w:t></w:r></w:p>` )
                                                                data     = ls_values )->document( ) ) ).

  ENDMETHOD.

  METHOD bound_content_control.

    " Word writes the bound value over the text when it opens the document
    DATA lv_binding TYPE string.
    DATA lv_other TYPE string.
    DATA lv_template TYPE string.
    DATA lv_unknown TYPE string.
    lv_binding = `<w:dataBinding w:xpath="/a" w:storeItemID="{0}"/>`.
    lv_other = `<w:p><w:sdt><w:sdtPr><w:dataBinding w:xpath="/a" w:storeItemID="{0}"/></w:sdtPr>`
                  && `<w:sdtContent><w:r><w:t>Title</w:t></w:r></w:sdtContent></w:sdt></w:p>`.
    lv_template = |<w:p><w:sdt><w:sdtPr><w:id w:val="1"/><w:showingPlcHdr/>{ lv_binding }<w:text/></w:sdtPr>|
                     && `<w:sdtContent><w:r><w:t>{NAME}</w:t></w:r></w:sdtContent></w:sdt></w:p>` && lv_other.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:sdt><w:sdtPr><w:id w:val="1"/><w:text/></w:sdtPr>`
           && `<w:sdtContent><w:r><w:t xml:space="preserve">ACME GmbH</w:t></w:r></w:sdtContent></w:sdt></w:p>` && lv_other
        act = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_template )
                                                                data     = ltcl_data=>values( ) )->document( ) ) ).
    " nothing filled: nothing changed
    lv_unknown = replace( val  = lv_template
                                sub  = `{NAME}`
                                with = `{UNKNOWN}` ).
    cl_abap_unit_assert=>assert_equals( exp = lv_unknown
                                        act = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill(
                                                                      template = ltcl_data=>template( lv_unknown )
                                                                      data     = ltcl_data=>values( ) )->document( ) ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_repeat DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! A paragraph of one run
    CLASS-METHODS p
      IMPORTING
        !text         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A table of one column, its rows of one paragraph each
    CLASS-METHODS table
      IMPORTING
        !rows         TYPE string_table
      RETURNING
        VALUE(result) TYPE string.

    "! The body of a template filled with the order
    CLASS-METHODS filled
      IMPORTING
        !body         TYPE string
      RETURNING
        VALUE(result) TYPE string.

  PRIVATE SECTION.

    METHODS table_row FOR TESTING.
    METHODS table_row_empty FOR TESTING.
    METHODS table_row_only_row FOR TESTING.
    METHODS table_rows_repeated FOR TESTING.
    METHODS rows_of_values FOR TESTING.
    METHODS section_break_kept FOR TESTING.
    METHODS content_control_emptied FOR TESTING.
    METHODS paragraphs FOR TESTING.
    METHODS paragraphs_empty FOR TESTING.
    METHODS block_with_table FOR TESTING.
    METHODS in_one_paragraph FOR TESTING.
    METHODS in_one_run FOR TESTING.
    METHODS in_one_paragraph_empty FOR TESTING.
    METHODS two_in_one_paragraph FOR TESTING.
    METHODS outer_name_inside FOR TESTING.
    METHODS no_end FOR TESTING.
    METHODS no_table FOR TESTING.
    METHODS row_of_one_cell FOR TESTING.
    METHODS rows_in_a_content_control FOR TESTING.
    METHODS bookmark_end_in_a_cell FOR TESTING.
    METHODS block_in_a_repeated_row FOR TESTING.
    METHODS table_row_file FOR TESTING.
    METHODS word_templates FOR TESTING.

ENDCLASS.


CLASS ltcl_repeat IMPLEMENTATION.

  METHOD p.

    result = |<w:p><w:r><w:t>{ text }</w:t></w:r></w:p>|.

  ENDMETHOD.

  METHOD table.
    DATA lv_row LIKE LINE OF rows.

    result = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>`.
    LOOP AT rows INTO lv_row.
      result = result && |<w:tr><w:tc>{ p( lv_row ) }</w:tc></w:tr>|.
    ENDLOOP.
    result = result && `</w:tbl>`.

  ENDMETHOD.

  METHOD filled.

    result = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( body )
                                                               data     = ltcl_data=>order( ) )->document( ) ).

  ENDMETHOD.

  METHOD table_row.

    DATA lv_row TYPE string.
    lv_row = `<w:tr><w:tc><w:p><w:r><w:t>{#T_ITEMS}{POSNR}</w:t></w:r></w:p></w:tc>`
                && `<w:tc><w:p><w:r><w:t>{MATNR}{/T_ITEMS}</w:t></w:r></w:p></w:tc></w:tr>`.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:tbl><w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">Item</w:t></w:r></w:p></w:tc></w:tr>`
           && `<w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">000010</w:t></w:r></w:p></w:tc>`
           && `<w:tc><w:p><w:r><w:t xml:space="preserve">A-100</w:t></w:r></w:p></w:tc></w:tr>`
           && `<w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">000020</w:t></w:r></w:p></w:tc>`
           && `<w:tc><w:p><w:r><w:t xml:space="preserve">B-200</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
        act = replace( val  = filled( `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>{NAME}</w:t></w:r></w:p></w:tc></w:tr>` && lv_row && `</w:tbl>` )
                       sub  = `ACME GmbH`
                       with = `Item` ) ).

  ENDMETHOD.

  METHOD table_row_empty.

    DATA lv_row TYPE string.
    DATA lv_head TYPE string.
    lv_row = `<w:tr><w:tc><w:p><w:r><w:t>{#T_NONE}{POSNR}</w:t></w:r></w:p></w:tc>`
                && `<w:tc><w:p><w:r><w:t>{MATNR}{/T_NONE}</w:t></w:r></w:p></w:tc></w:tr>`.
    lv_head = `<w:tr><w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc></w:tr>`.

    cl_abap_unit_assert=>assert_equals( exp = `<w:tbl>` && lv_head && `</w:tbl>`
                                        act = filled( `<w:tbl>` && lv_head && lv_row && `</w:tbl>` ) ).

  ENDMETHOD.

  METHOD table_row_only_row.

    " the table loses its only row: it goes, the paragraph after it stays
    DATA lv_row TYPE string.
    lv_row = `<w:tr><w:tc><w:p><w:r><w:t>{#T_NONE}{POSNR}</w:t></w:r></w:p></w:tc>`
                && `<w:tc><w:p><w:r><w:t>{MATNR}{/T_NONE}</w:t></w:r></w:p></w:tc></w:tr>`.

    cl_abap_unit_assert=>assert_equals( exp = p( `End` )
                                        act = filled( `<w:tbl><w:tblPr/>` && lv_row && `</w:tbl>` && p( `End` ) ) ).

  ENDMETHOD.

  METHOD table_rows_repeated.

    " two rows for each item: the markers stand in two rows of the table
    DATA lv_rows TYPE string.
    DATA lv_xml TYPE string.
    lv_rows = `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>` && p( `{#T_ITEMS}{MATNR}` ) && `</w:tc></w:tr>`
                 && `<w:tr><w:tc>` && p( `{POSNR}` ) && `</w:tc><w:tc>` && p( `{MENGE}{/T_ITEMS}` ) && `</w:tc></w:tr>`.
    lv_xml = replace( val  = filled( `<w:tbl><w:tr><w:tc>` && p( `Item` ) && `</w:tc></w:tr>` && lv_rows && `</w:tbl>` )
                            sub  = ` xml:space="preserve"`
                            with = ``
                            occ  = 0 ).

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:tbl><w:tr><w:tc>` && p( `Item` ) && `</w:tc></w:tr>`
           && `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>` && p( `A-100` ) && `</w:tc></w:tr>`
           && `<w:tr><w:tc>` && p( `000010` ) && `</w:tc><w:tc>` && p( `3` ) && `</w:tc></w:tr>`
           && `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>` && p( `B-200` ) && `</w:tc></w:tr>`
           && `<w:tr><w:tc>` && p( `000020` ) && `</w:tc><w:tc>` && p( `7` ) && `</w:tc></w:tr></w:tbl>`
        act = lv_xml ).
    " a condition over two rows
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:tbl><w:tr><w:tc>` && p( `Item` ) && `</w:tc></w:tr></w:tbl>`
        act = filled( `<w:tbl><w:tr><w:tc>` && p( `Item` ) && `</w:tc></w:tr><w:tr><w:tc>` && p( `{?T_NONE}a` )
                   && `</w:tc></w:tr><w:tr><w:tc>` && p( `b{/T_NONE}` ) && `</w:tc></w:tr></w:tbl>` ) ).

  ENDMETHOD.

  METHOD rows_of_values.

    TYPES: BEGIN OF ty_s_data,
             t_note TYPE string_table,
             t_page TYPE STANDARD TABLE OF i WITH DEFAULT KEY,
           END OF ty_s_data.

    DATA temp13 TYPE ty_s_data.
    DATA temp8 TYPE string_table.
    DATA temp10 TYPE ty_s_data-t_page.
    DATA ls_data LIKE temp13.
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    CLEAR temp13.
    CLEAR temp8.
    INSERT `one` INTO TABLE temp8.
    INSERT `` INTO TABLE temp8.
    INSERT `two` INTO TABLE temp8.
    temp13-t_note = temp8.
    CLEAR temp10.
    INSERT 3 INTO TABLE temp10.
    INSERT 12 INTO TABLE temp10.
    temp13-t_page = temp10.
    ls_data = temp13.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill(
        template = ltcl_data=>template( p( `{#T_NOTE}[{TABLE_LINE}{!TABLE_LINE}-{/TABLE_LINE}]{/T_NOTE}{#T_PAGE}{table_line:number} {/T_PAGE}` ) )
        data     = ls_data ).

    cl_abap_unit_assert=>assert_initial( lo_filled->missing( ) ).
    cl_abap_unit_assert=>assert_equals( exp = `[one][-][two]3 12 `
                                        act = zabapdoc_cl_adoc_docx_reader=>load( lo_filled->document( ) )->text( ) ).

  ENDMETHOD.

  METHOD section_break_kept.

    " the break stands in the paragraph of a marker: its section is no part of the block
    DATA lv_break TYPE string.
    DATA lv_kept TYPE string.
    lv_break = `<w:pPr><w:jc w:val="center"/><w:sectPr w:rsidR="00A1"><w:pgSz w:w="16838" w:h="11906"/></w:sectPr></w:pPr>`.
    lv_kept = `<w:p><w:pPr><w:sectPr w:rsidR="00A1"><w:pgSz w:w="16838" w:h="11906"/></w:sectPr></w:pPr></w:p>`.

    cl_abap_unit_assert=>assert_equals(
        exp = p( `Items` ) && lv_kept && p( `End` )
        act = filled( p( `Items` ) && p( `{#T_NONE}` ) && p( `{MATNR}` )
                   && `<w:p>` && lv_break && `<w:r><w:t>{/T_NONE}</w:t></w:r></w:p>` && p( `End` ) ) ).
    cl_abap_unit_assert=>assert_equals(
        exp = p( `Items` ) && lv_kept && p( `A` ) && p( `End` )
        act = filled( p( `Items` ) && `<w:p>` && lv_break && `<w:r><w:t>{?NAME}</w:t></w:r></w:p>`
                   && p( `A` ) && p( `{/NAME}` ) && p( `End` ) ) ).

  ENDMETHOD.

  METHOD content_control_emptied.

    " a content control beside the paragraphs holds one at least
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>`
        act = filled( `<w:sdt><w:sdtPr/><w:sdtContent>` && p( `{#T_NONE}` ) && p( `{MATNR}` ) && p( `{/T_NONE}` )
                   && `</w:sdtContent></w:sdt>` ) ).
    " one of a row and one of runs do not
    cl_abap_unit_assert=>assert_char_np(
        act = filled( `<w:p><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>{?T_NONE}</w:t></w:r><w:r><w:t>{/T_NONE}</w:t></w:r>`
                   && `</w:sdtContent></w:sdt></w:p>` )
        exp = `*<w:p/>*` ).

  ENDMETHOD.

  METHOD paragraphs.

    cl_abap_unit_assert=>assert_equals(
        exp = p( `Items:` )
           && `<w:p><w:r><w:t xml:space="preserve">A-100: 3</w:t></w:r></w:p>`
           && `<w:p><w:r><w:t xml:space="preserve">B-200: 7</w:t></w:r></w:p>`
           && p( `End` )
        act = filled( p( `Items:` ) && p( `{#T_ITEMS}` ) && p( `{MATNR}: {MENGE}` ) && p( `{/T_ITEMS}` ) && p( `End` ) ) ).

  ENDMETHOD.

  METHOD paragraphs_empty.

    cl_abap_unit_assert=>assert_equals(
        exp = p( `Items:` ) && p( `End` )
        act = filled( p( `Items:` ) && p( `{#T_NONE}` ) && p( `{MATNR}` ) && p( `{/T_NONE}` ) && p( `End` ) ) ).

  ENDMETHOD.

  METHOD block_with_table.

    DATA temp14 TYPE string_table.
    DATA temp12 TYPE string_table.
    DATA temp7 TYPE string_table.
    CLEAR temp14.
    INSERT `A-100` INTO TABLE temp14.
    CLEAR temp12.
    INSERT `B-200` INTO TABLE temp12.
    CLEAR temp7.
    INSERT `{MATNR}` INTO TABLE temp7.
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Item 000010</w:t></w:r></w:p>`
           && replace( val  = table( temp14 )
                       sub  = `<w:t>`
                       with = `<w:t xml:space="preserve">` )
           && `<w:p><w:r><w:t xml:space="preserve">Item 000020</w:t></w:r></w:p>`
           && replace( val  = table( temp12 )
                       sub  = `<w:t>`
                       with = `<w:t xml:space="preserve">` )
        act = filled( p( `{#T_ITEMS}` ) && p( `Item {POSNR}` ) && table( temp7 ) && p( `{/T_ITEMS}` ) ) ).

  ENDMETHOD.

  METHOD in_one_paragraph.

    " the markers in runs of their own: the runs between them are repeated
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Items: </w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">A-100</w:t></w:r><w:r><w:t xml:space="preserve">, </w:t></w:r>`
           && `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">B-200</w:t></w:r><w:r><w:t xml:space="preserve">, </w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">.</w:t></w:r></w:p>`
        act = filled( `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Items: {#T_ITEMS}</w:t></w:r>`
                   && `<w:r><w:rPr><w:b/></w:rPr><w:t>{MATNR}</w:t></w:r><w:r><w:t xml:space="preserve">, {/T_ITEMS}.</w:t></w:r></w:p>` ) ).

  ENDMETHOD.

  METHOD in_one_run.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Items: </w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">A-100 </w:t></w:r><w:r><w:t xml:space="preserve">B-200 </w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">end</w:t></w:r></w:p>`
        act = filled( p( `Items: {#T_ITEMS}{MATNR} {/T_ITEMS}end` ) ) ).

  ENDMETHOD.

  METHOD in_one_paragraph_empty.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Items: </w:t></w:r><w:r><w:t xml:space="preserve">.</w:t></w:r></w:p>`
        act = filled( p( `Items: {#T_NONE}{MATNR}, {/T_NONE}.` ) ) ).

  ENDMETHOD.

  METHOD two_in_one_paragraph.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">A-100 </w:t></w:r><w:r><w:t xml:space="preserve">B-200 </w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">and </w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">000010 </w:t></w:r><w:r><w:t xml:space="preserve">000020 </w:t></w:r></w:p>`
        act = filled( p( `{#T_ITEMS}{MATNR} {/T_ITEMS}and {#T_ITEMS}{POSNR} {/T_ITEMS}` ) ) ).

  ENDMETHOD.

  METHOD outer_name_inside.

    " NAME is no component of a row: it is taken from the order
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">A-100 for ACME GmbH</w:t></w:r></w:p>`
           && `<w:p><w:r><w:t xml:space="preserve">B-200 for ACME GmbH</w:t></w:r></w:p>`
        act = filled( p( `{#T_ITEMS}` ) && p( `{MATNR} for {NAME}` ) && p( `{/T_ITEMS}` ) ) ).

  ENDMETHOD.

  METHOD no_end.

    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp16 TYPE string_table.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( p( `{#T_ITEMS}` ) && p( `{NAME}` ) )
                                                       data     = ltcl_data=>order( ) ).

    cl_abap_unit_assert=>assert_equals( exp = p( `{#T_ITEMS}` ) && `<w:p><w:r><w:t xml:space="preserve">ACME GmbH</w:t></w:r></w:p>`
                                        act = ltcl_data=>body( lo_filled->document( ) ) ).
    CLEAR temp16.
    INSERT `{#T_ITEMS}` INTO TABLE temp16.
    cl_abap_unit_assert=>assert_equals( exp = temp16
                                        act = lo_filled->missing( ) ).

  ENDMETHOD.

  METHOD no_table.

    " NAME is no table, T_OTHER no component: the markers stay and are listed
    DATA lv_body TYPE string.
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp18 TYPE string_table.
    lv_body = p( `{#NAME}` ) && p( `x` ) && p( `{/NAME}` ) && p( `{#T_OTHER}y{/T_OTHER}` ).
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_body )
                                                       data     = ltcl_data=>order( ) ).

    cl_abap_unit_assert=>assert_equals( exp = lv_body
                                        act = ltcl_data=>body( lo_filled->document( ) ) ).
    CLEAR temp18.
    INSERT `{#NAME}` INTO TABLE temp18.
    INSERT `{/NAME}` INTO TABLE temp18.
    INSERT `{#T_OTHER}` INTO TABLE temp18.
    INSERT `{/T_OTHER}` INTO TABLE temp18.
    cl_abap_unit_assert=>assert_equals( exp = temp18
                                        act = lo_filled->missing( ) ).

  ENDMETHOD.

  METHOD rows_in_a_content_control.

    " a table whose rows stand in a content control has rows: it stays
    DATA lv_table TYPE string.
    DATA lv_inner TYPE string.
    lv_table = `<w:tbl><w:tblPr/><w:sdt><w:sdtContent><w:tr><w:tc>` && p( `Total` )
                  && `</w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>`.
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">ACME GmbH</w:t></w:r></w:p>` && lv_table && p( `End` )
        act = filled( p( `{NAME}` ) && lv_table && p( `End` ) ) ).
    " one that loses the only row in it goes, the table around it stays
    lv_inner = `<w:tbl><w:sdt><w:sdtContent><w:tr><w:tc>` && p( `{#T_NONE}{MATNR}{/T_NONE}` ) && p( `{?T_NONE}` )
                  && p( `{/T_NONE}` ) && `</w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>`.
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:tbl><w:tr><w:tc>` && p( `End` ) && `</w:tc></w:tr></w:tbl>`
        act = filled( `<w:tbl><w:tr><w:tc>` && lv_inner && p( `End` ) && `</w:tc></w:tr></w:tbl>` ) ).

  ENDMETHOD.

  METHOD block_in_a_repeated_row.

    " a block of one paragraph before the marker of its row, then one behind the
    " table: the row takes the first with it, the last is expanded on its own; the
    " content of the blocks is reported before the text around them
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA lv_body TYPE string.
    DATA temp20 TYPE string_table.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill(
        template = ltcl_data=>template( p( `{A}` )
                                     && `<w:tbl><w:tr><w:tc>` && p( `{?NAME}{MATNR}{B}{/NAME}{#T_ITEMS}` ) && `</w:tc><w:tc>`
                                     && p( `{POSNR}{/T_ITEMS}` ) && `</w:tc></w:tr></w:tbl>`
                                     && p( `{?NAME}{C}{/NAME}` ) )
        data     = ltcl_data=>order( ) ).
    lv_body = ltcl_data=>body( lo_filled->document( ) ).

    cl_abap_unit_assert=>assert_equals( exp = 2
                                        act = count( val = lv_body
                                                     sub = `<w:tr>` ) ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_body
                                         exp = `*{A}*{B}*000010*{B}*000020*</w:tbl>*{C}*` ).
    CLEAR temp20.
    INSERT `{MATNR}` INTO TABLE temp20.
    INSERT `{B}` INTO TABLE temp20.
    INSERT `{C}` INTO TABLE temp20.
    INSERT `{A}` INTO TABLE temp20.
    cl_abap_unit_assert=>assert_equals( exp = temp20
                                        act = lo_filled->missing( ) ).

  ENDMETHOD.

  METHOD bookmark_end_in_a_cell.

    " a cell whose last paragraph is followed by the end of a bookmark is complete:
    " filling another paragraph adds no empty one to it
    DATA lv_table TYPE string.
    lv_table = `<w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:id="0" w:name="a"/><w:r><w:t>Total</w:t></w:r></w:p>`
                  && `<w:bookmarkEnd w:id="0"/></w:tc></w:tr></w:tbl>`.
    cl_abap_unit_assert=>assert_equals(
        exp = lv_table && `<w:p><w:r><w:t xml:space="preserve">ACME GmbH</w:t></w:r></w:p>`
        act = filled( lv_table && p( `{NAME}` ) ) ).

  ENDMETHOD.

  METHOD row_of_one_cell.

    " both markers in one row, in two paragraphs of one cell: the row is repeated
    DATA lv_row TYPE string.
    lv_row = `<w:tr><w:tc>` && p( `{#T_ITEMS}` ) && p( `{MATNR}` ) && p( `{/T_ITEMS}` ) && `</w:tc></w:tr>`.

    cl_abap_unit_assert=>assert_equals(
        exp = replace( val  = `<w:tbl><w:tr><w:tc><w:p><w:r><w:t></w:t></w:r></w:p><w:p><w:r><w:t>A-100</w:t></w:r></w:p>`
                           && `<w:p><w:r><w:t></w:t></w:r></w:p></w:tc></w:tr>`
                           && `<w:tr><w:tc><w:p><w:r><w:t></w:t></w:r></w:p><w:p><w:r><w:t>B-200</w:t></w:r></w:p>`
                           && `<w:p><w:r><w:t></w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
                       sub  = `<w:t>`
                       with = `<w:t xml:space="preserve">`
                       occ  = 0 )
        act = filled( `<w:tbl>` && lv_row && `</w:tbl>` ) ).
    " none: the table loses its only row and goes
    cl_abap_unit_assert=>assert_equals(
        exp = p( `End` )
        act = filled( `<w:tbl>` && replace( val  = lv_row
                                            sub  = `T_ITEMS`
                                            with = `T_NONE`
                                            occ  = 0 ) && `</w:tbl>` && p( `End` ) ) ).

  ENDMETHOD.

  METHOD word_templates.

    " the templates saved by Word (test/README.md) - none until they are there
    DATA temp22 TYPE string_table.
    DATA lv_name LIKE LINE OF temp22.
      DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    temp22 = ltcl_files=>word_names( ).
    LOOP AT temp22 INTO lv_name.
      IF lv_name <> `placeholder` AND lv_name <> `split` AND lv_name <> `values` AND lv_name <> `table-row`.
        CONTINUE.
      ENDIF.
      lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>word( lv_name )
                                                         data     = ltcl_data=>all( ) ).
      cl_abap_unit_assert=>assert_initial( act = lo_filled->missing( )
                                           msg = |test/word/{ lv_name }.docx: placeholders not replaced| ).
    ENDLOOP.

  ENDMETHOD.

  METHOD table_row_file.

    DATA lv_xml TYPE string.
    lv_xml = zabapdoc_cl_adoc_docx_pkg=>load(
                       zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `table-row` )
                                                        data     = ltcl_data=>order( ) )->document( ) )->get_text( `word/document.xml` ).

    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*>Delivery note DN-2027-001<*>000010<*>A-100<*>3<*>000020<*>B-200<*>7<*>ACME GmbH<*` ).
    cl_abap_unit_assert=>assert_char_np( act = lv_xml
                                         exp = `*T_ITEMS*` ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_nested DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! The body of a template filled with the delivery
    CLASS-METHODS filled
      IMPORTING
        !body         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A paragraph as fill( ) writes it: one run, the text preserved
    CLASS-METHODS p
      IMPORTING
        !text         TYPE string
      RETURNING
        VALUE(result) TYPE string.

  PRIVATE SECTION.

    METHODS paragraphs_in_paragraphs FOR TESTING.
    METHODS text_in_a_row FOR TESTING.
    METHODS names_of_every_level FOR TESTING.
    METHODS rows_in_a_block FOR TESTING.
    METHODS in_one_paragraph FOR TESTING.
    METHODS condition_in_one_paragraph FOR TESTING.

ENDCLASS.


CLASS ltcl_nested IMPLEMENTATION.

  METHOD filled.

    result = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( body )
                                                               data     = ltcl_data=>delivery( ) )->document( ) ).

  ENDMETHOD.

  METHOD p.

    result = |<w:p><w:r><w:t xml:space="preserve">{ text }</w:t></w:r></w:p>|.

  ENDMETHOD.

  METHOD paragraphs_in_paragraphs.

    cl_abap_unit_assert=>assert_equals(
        exp = p( `A-100` ) && p( `- S1` ) && p( `- S2` ) && p( `B-200` ) && p( `C-300` ) && p( `- S3` )
        act = filled( ltcl_repeat=>p( `{#T_ITEMS}` ) && ltcl_repeat=>p( `{MATNR}` )
                   && ltcl_repeat=>p( `{#T_SERIALS}` ) && ltcl_repeat=>p( `- {SERNR}` ) && ltcl_repeat=>p( `{/T_SERIALS}` )
                   && ltcl_repeat=>p( `{/T_ITEMS}` ) ) ).

  ENDMETHOD.

  METHOD text_in_a_row.

    " the row once per item, the serial numbers of the item in its second cell
    DATA lv_xml TYPE string.
    lv_xml = filled( `<w:tbl><w:tr><w:tc>` && ltcl_repeat=>p( `{#T_ITEMS}{MATNR}` ) && `</w:tc>`
                        && `<w:tc>` && ltcl_repeat=>p( `{#T_SERIALS}{SERNR} {/T_SERIALS}{/T_ITEMS}` ) && `</w:tc></w:tr></w:tbl>` ).

    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = count( val = lv_xml
                                                     sub = `<w:tr>` ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_xml
        exp = `<w:tbl><w:tr>*>A-100<*>S1 <*>S2 <*</w:tr><w:tr>*>B-200<*</w:tr><w:tr>*>C-300<*>S3 <*</w:tr></w:tbl>` ).
    cl_abap_unit_assert=>assert_char_np( act = lv_xml
                                         exp = `*{*` ).

  ENDMETHOD.

  METHOD names_of_every_level.

    cl_abap_unit_assert=>assert_equals(
        exp = p( `S1 of A-100 for Example AG` ) && p( `S2 of A-100 for Example AG` ) && p( `S3 of C-300 for Example AG` )
        act = filled( ltcl_repeat=>p( `{#T_ITEMS}` ) && ltcl_repeat=>p( `{#T_SERIALS}` )
                   && ltcl_repeat=>p( `{SERNR} of {MATNR} for {NAME}` )
                   && ltcl_repeat=>p( `{/T_SERIALS}` ) && ltcl_repeat=>p( `{/T_ITEMS}` ) ) ).

  ENDMETHOD.

  METHOD rows_in_a_block.

    " a block per item that holds a table, its rows the serial numbers
    DATA lv_row TYPE string.
    DATA lv_xml TYPE string.
    lv_row = `<w:tr><w:tc>` && ltcl_repeat=>p( `{#T_SERIALS}{SERNR}` ) && `</w:tc>`
                && `<w:tc>` && ltcl_repeat=>p( `{MATNR}{/T_SERIALS}` ) && `</w:tc></w:tr>`.
    lv_xml = filled( ltcl_repeat=>p( `{#T_ITEMS}` ) && ltcl_repeat=>p( `Item {MATNR}` )
                        && `<w:tbl>` && lv_row && `</w:tbl>` && ltcl_repeat=>p( `{/T_ITEMS}` ) ).

    " B-200 has no serial number: its table lost its only row and went
    cl_abap_unit_assert=>assert_equals( exp = 2
                                        act = count( val = lv_xml
                                                     sub = `<w:tbl>` ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_xml
        exp = `*>Item A-100<*<w:tbl>*>S1<*>A-100<*>S2<*>A-100<*</w:tbl>*>Item B-200<*>Item C-300<*<w:tbl>*>S3<*>C-300<*</w:tbl>` ).

  ENDMETHOD.

  METHOD in_one_paragraph.

    " a repeat in a repeat, all four markers in one paragraph: the content of the
    " outer block is runs without a paragraph around them
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill(
                          template = ltcl_data=>template(
                                         ltcl_repeat=>p( `{#T_ITEMS}{MATNR}:{#T_SERIALS} {SERNR}{/T_SERIALS}; {/T_ITEMS}` ) )
                          data     = ltcl_data=>delivery( ) ).

    cl_abap_unit_assert=>assert_equals( exp = `A-100: S1 S2; B-200:; C-300: S3; `
                                        act = zabapdoc_cl_adoc_docx_reader=>load( lo_filled->document( ) )->text( ) ).
    cl_abap_unit_assert=>assert_initial( lo_filled->missing( ) ).

  ENDMETHOD.

  METHOD condition_in_one_paragraph.

    " a list in a sentence: what stands behind an item depends on the item
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill(
                          template = ltcl_data=>template( ltcl_repeat=>p(
                              `{#T_ITEMS}{MATNR}{?T_SERIALS} (serials){/T_SERIALS}{!T_SERIALS} (none){/T_SERIALS}, {/T_ITEMS}` ) )
                          data     = ltcl_data=>delivery( ) ).

    cl_abap_unit_assert=>assert_equals( exp = `A-100 (serials), B-200 (none), C-300 (serials), `
                                        act = zabapdoc_cl_adoc_docx_reader=>load( lo_filled->document( ) )->text( ) ).
    cl_abap_unit_assert=>assert_initial( lo_filled->missing( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_conditions DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    "! The body of a template filled with the order: NAME is set, T_NONE empty, NOTE is no component
    CLASS-METHODS filled
      IMPORTING
        !body         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    METHODS in_one_paragraph FOR TESTING.
    METHODS in_one_row FOR TESTING.
    METHODS paragraphs FOR TESTING.
    METHODS table_initial FOR TESTING.
    METHODS inside_a_repeat FOR TESTING.
    METHODS nested_conditions FOR TESTING.
    METHODS unknown_name FOR TESTING.

ENDCLASS.


CLASS ltcl_conditions IMPLEMENTATION.

  METHOD filled.

    result = ltcl_repeat=>filled( body ).

  ENDMETHOD.

  METHOD in_one_paragraph.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">To </w:t></w:r><w:r><w:t xml:space="preserve">ACME GmbH</w:t></w:r>`
           && `<w:r><w:t xml:space="preserve">.</w:t></w:r></w:p>`
        act = filled( ltcl_repeat=>p( `To {?NAME}{NAME}{/NAME}{!NAME}nobody{/NAME}.` ) ) ).

  ENDMETHOD.

  METHOD in_one_row.

    DATA lv_kept TYPE string.
    DATA lv_gone TYPE string.
    lv_kept = `<w:tr><w:tc>` && ltcl_repeat=>p( `{?NAME}Customer` ) && `</w:tc>`
                 && `<w:tc>` && ltcl_repeat=>p( `{NAME}{/NAME}` ) && `</w:tc></w:tr>`.
    lv_gone = `<w:tr><w:tc>` && ltcl_repeat=>p( `{!NAME}No customer` ) && `</w:tc>`
                 && `<w:tc>` && ltcl_repeat=>p( `-{/NAME}` ) && `</w:tc></w:tr>`.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:tbl><w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">Customer</w:t></w:r></w:p></w:tc>`
           && `<w:tc><w:p><w:r><w:t xml:space="preserve">ACME GmbH</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`
        act = filled( `<w:tbl>` && lv_kept && lv_gone && `</w:tbl>` ) ).

  ENDMETHOD.

  METHOD paragraphs.

    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:t xml:space="preserve">Dear ACME GmbH,</w:t></w:r></w:p>` && ltcl_repeat=>p( `End` )
        act = filled( ltcl_repeat=>p( `{?NAME}` ) && ltcl_repeat=>p( `Dear {NAME},` ) && ltcl_repeat=>p( `{/NAME}` )
                   && ltcl_repeat=>p( `{!NAME}` ) && ltcl_repeat=>p( `Dear customer,` ) && ltcl_repeat=>p( `{/NAME}` )
                   && ltcl_repeat=>p( `End` ) ) ).

  ENDMETHOD.

  METHOD table_initial.

    " a table without rows is initial
    cl_abap_unit_assert=>assert_equals(
        exp = ltcl_repeat=>p( `No items.` ) && ltcl_repeat=>p( `2 items.` )
        act = replace( val  = filled( ltcl_repeat=>p( `{!T_NONE}` ) && ltcl_repeat=>p( `No items.` ) && ltcl_repeat=>p( `{/T_NONE}` )
                                   && ltcl_repeat=>p( `{?T_NONE}` ) && ltcl_repeat=>p( `Items.` ) && ltcl_repeat=>p( `{/T_NONE}` )
                                   && ltcl_repeat=>p( `{?T_ITEMS}` ) && ltcl_repeat=>p( `2 items.` ) && ltcl_repeat=>p( `{/T_ITEMS}` ) )
                       sub  = ` xml:space="preserve"`
                       with = ``
                       occ  = 0 ) ).

  ENDMETHOD.

  METHOD inside_a_repeat.

    " MENGE of the row: 3 and 7
    DATA lv_xml TYPE string.
    lv_xml = filled( ltcl_repeat=>p( `{#T_ITEMS}` )
                        && ltcl_repeat=>p( `{MATNR}{?MENGE} x {MENGE}{/MENGE}` )
                        && ltcl_repeat=>p( `{/T_ITEMS}` ) ).

    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*>A-100<*> x 3<*>B-200<*> x 7<*` ).

  ENDMETHOD.

  METHOD nested_conditions.

    cl_abap_unit_assert=>assert_equals(
        exp = ltcl_repeat=>p( `in` )
        act = replace( val  = filled( ltcl_repeat=>p( `{?NAME}` ) && ltcl_repeat=>p( `{!T_NONE}` ) && ltcl_repeat=>p( `in` )
                                   && ltcl_repeat=>p( `{/T_NONE}` ) && ltcl_repeat=>p( `{/NAME}` ) )
                       sub  = ` xml:space="preserve"`
                       with = ``
                       occ  = 0 ) ).

  ENDMETHOD.

  METHOD unknown_name.

    DATA lv_body TYPE string.
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp23 TYPE string_table.
    lv_body = ltcl_repeat=>p( `{?NOTE}` ) && ltcl_repeat=>p( `x` ) && ltcl_repeat=>p( `{/NOTE}` ).
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_body )
                                                       data     = ltcl_data=>order( ) ).

    cl_abap_unit_assert=>assert_equals( exp = lv_body
                                        act = ltcl_data=>body( lo_filled->document( ) ) ).
    CLEAR temp23.
    INSERT `{?NOTE}` INTO TABLE temp23.
    INSERT `{/NOTE}` INTO TABLE temp23.
    cl_abap_unit_assert=>assert_equals( exp = temp23
                                        act = lo_filled->missing( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_ids DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    "! The main document of picture-bookmark.docx filled with the order
    CLASS-METHODS filled
      IMPORTING
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE string.

    METHODS picture_and_bookmark_repeated FOR TESTING.
    METHODS once_unchanged FOR TESTING.
    METHODS name_taken FOR TESTING.
    METHODS attribute_on_a_line_of_its_own FOR TESTING.
    METHODS bookmark_across_a_repeat FOR TESTING.
    METHODS half_of_a_bookmark_kept FOR TESTING.

ENDCLASS.


CLASS ltcl_ids IMPLEMENTATION.

  METHOD filled.

    result = zabapdoc_cl_adoc_docx_pkg=>load(
                 zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `picture-bookmark` )
                                                  data     = data )->document( ) )->get_text( `word/document.xml` ).

  ENDMETHOD.

  METHOD picture_and_bookmark_repeated.

    DATA lv_xml TYPE string.
    lv_xml = filled( ltcl_data=>order( ) ).

    " the first copy keeps the ids of the template, the second gets the next free ones
    cl_abap_unit_assert=>assert_char_cp(
        act = lv_xml
        exp = `*<w:bookmarkStart w:id="0" w:name="top"/>*<w:bookmarkEnd w:id="0"/>*`
           && `<w:bookmarkStart w:id="1" w:name="item"/>*>A-100<*<w:bookmarkEnd w:id="1"/>*<wp:docPr id="1" name="Picture 1"*`
           && `<w:bookmarkStart w:id="2" w:name="item_2"/>*>B-200<*<w:bookmarkEnd w:id="2"/>*<wp:docPr id="2" name="Picture 1"*` ).

  ENDMETHOD.

  METHOD once_unchanged.

    DATA ls_order TYPE ltcl_data=>ty_s_order.
    DATA lv_xml TYPE string.
    ls_order = ltcl_data=>order( ).
    DELETE ls_order-t_items FROM 2.
    lv_xml = filled( ls_order ).

    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = count( val = lv_xml
                                                     sub = `<wp:docPr ` ) ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<w:bookmarkStart w:id="1" w:name="item"/>*<wp:docPr id="1" *` ).

  ENDMETHOD.

  METHOD attribute_on_a_line_of_its_own.

    " a line feed, not a blank, before the id and the name
    DATA lv_xml TYPE string.
    lv_xml = ltcl_repeat=>filled( ltcl_repeat=>p( `{#T_ITEMS}` )
                                     && |<w:p><w:bookmarkStart\nw:id="3"\nw:name="item"/><w:bookmarkEnd\nw:id="3"/></w:p>|
                                     && ltcl_repeat=>p( `{/T_ITEMS}` ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = |<w:p><w:bookmarkStart\nw:id="3"\nw:name="item"/><w:bookmarkEnd\nw:id="3"/></w:p>|
           && |<w:p><w:bookmarkStart\nw:id="4"\nw:name="item_2"/><w:bookmarkEnd\nw:id="4"/></w:p>|
        act = lv_xml ).

  ENDMETHOD.

  METHOD bookmark_across_a_repeat.

    " it starts in the block and ends behind it: one end cannot close two bookmarks,
    " so the first copy keeps the start and the others have none
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:bookmarkStart w:id="3" w:name="a"/></w:p><w:p></w:p><w:p><w:bookmarkEnd w:id="3"/></w:p>`
        act = ltcl_repeat=>filled( ltcl_repeat=>p( `{#T_ITEMS}` )
                                && `<w:p><w:bookmarkStart w:id="3" w:name="a"/></w:p>`
                                && ltcl_repeat=>p( `{/T_ITEMS}` )
                                && `<w:p><w:bookmarkEnd w:id="3"/></w:p>` ) ).
    " it starts before the block and ends in it: the first end closes it
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:bookmarkStart w:id="3" w:name="a"/></w:p><w:p><w:bookmarkEnd w:id="3"/></w:p><w:p></w:p>`
        act = ltcl_repeat=>filled( `<w:p><w:bookmarkStart w:id="3" w:name="a"/></w:p>`
                                && ltcl_repeat=>p( `{#T_ITEMS}` )
                                && `<w:p><w:bookmarkEnd w:id="3"/></w:p>`
                                && ltcl_repeat=>p( `{/T_ITEMS}` ) ) ).

  ENDMETHOD.

  METHOD half_of_a_bookmark_kept.

    DATA lv_start TYPE string.
    DATA lv_end TYPE string.
    lv_start = `<w:bookmarkStart w:id="3" w:name="a"/>`.
    lv_end = `<w:bookmarkEnd w:id="3"/>`.

    " it ends in what goes, or starts there
    cl_abap_unit_assert=>assert_equals(
        exp = |<w:p>{ lv_start }</w:p>{ lv_end }{ ltcl_repeat=>p( `End` ) }|
        act = ltcl_repeat=>filled( |<w:p>{ lv_start }</w:p>| && ltcl_repeat=>p( `{#T_NONE}` )
                                && |<w:p>{ lv_end }</w:p>| && ltcl_repeat=>p( `{/T_NONE}` ) && ltcl_repeat=>p( `End` ) ) ).
    " it starts in the paragraph of the marker, around the block
    cl_abap_unit_assert=>assert_equals(
        exp = lv_start && ltcl_repeat=>p( `A` ) && |<w:p>{ lv_end }</w:p>|
        act = ltcl_repeat=>filled( |<w:p>{ lv_start }<w:r><w:t>\{?NAME\}</w:t></w:r></w:p>| && ltcl_repeat=>p( `A` )
                                && ltcl_repeat=>p( `{/NAME}` ) && |<w:p>{ lv_end }</w:p>| ) ).
    " from the one marker to the other
    cl_abap_unit_assert=>assert_equals(
        exp = lv_start && ltcl_repeat=>p( `A` ) && lv_end
        act = ltcl_repeat=>filled( |<w:p>{ lv_start }<w:r><w:t>\{?NAME\}</w:t></w:r></w:p>| && ltcl_repeat=>p( `A` )
                                && |<w:p><w:r><w:t>\{/NAME\}</w:t></w:r>{ lv_end }</w:p>| ) ).
    " both halves in what goes: the bookmark goes
    cl_abap_unit_assert=>assert_equals(
        exp = ltcl_repeat=>p( `End` )
        act = ltcl_repeat=>filled( ltcl_repeat=>p( `{#T_NONE}` ) && |<w:p>{ lv_start }{ lv_end }</w:p>|
                                && ltcl_repeat=>p( `{/T_NONE}` ) && ltcl_repeat=>p( `End` ) ) ).
    " in a table that goes
    cl_abap_unit_assert=>assert_equals(
        exp = |<w:p>{ lv_start }</w:p>{ lv_end }{ ltcl_repeat=>p( `End` ) }|
        act = ltcl_repeat=>filled( |<w:p>{ lv_start }</w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>\{#T_NONE\}</w:t></w:r></w:p><w:p>|
                                && |<w:r><w:t>\{/T_NONE\}</w:t></w:r>{ lv_end }</w:p></w:tc></w:tr></w:tbl>| && ltcl_repeat=>p( `End` ) ) ).

  ENDMETHOD.

  METHOD name_taken.

    " item_2 is taken: the copy of item becomes item_3
    DATA lv_body TYPE string.
    DATA lv_xml TYPE string.
    lv_body = `<w:p><w:bookmarkStart w:id="5" w:name="item_2"/><w:bookmarkEnd w:id="5"/></w:p>`
                 && ltcl_repeat=>p( `{#T_ITEMS}` )
                 && `<w:p><w:bookmarkStart w:id="3" w:name="Item"/><w:r><w:t>{MATNR}</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>`
                 && ltcl_repeat=>p( `{/T_ITEMS}` ).
    lv_xml = ltcl_repeat=>filled( lv_body ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_xml
        exp = `*w:id="5" w:name="item_2"*w:id="3" w:name="Item"*w:id="3"*w:id="6" w:name="Item_3"*w:id="6"*` ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_images DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    "! A paragraph with a drawing of the alternative text {LOGO}
    CLASS-METHODS drawing
      IMPORTING
        !graphic      TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! image.docx filled with the images of the tests
    CLASS-METHODS filled
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_pkg.

    METHODS replaced FOR TESTING.
    METHODS size_kept FOR TESTING.
    METHODS alternative_text_emptied FOR TESTING.
    METHODS initial_removes FOR TESTING.
    METHODS every_row_its_own FOR TESTING.
    METHODS type_by_first_bytes FOR TESTING.
    METHODS no_image_stays FOR TESTING.
    METHODS other_forms_go FOR TESTING.
    METHODS linked_picture FOR TESTING.
    METHODS no_picture FOR TESTING.

ENDCLASS.


CLASS ltcl_images IMPLEMENTATION.

  METHOD filled.

    result = zabapdoc_cl_adoc_docx_pkg=>load(
                 zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `image` )
                                                  data     = ltcl_data=>images( ) )->document( ) ).

  ENDMETHOD.

  METHOD replaced.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lt_rel TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_rel.
    DATA ls_rel LIKE LINE OF lt_rel.
    FIELD-SYMBOLS <temp14> LIKE LINE OF lt_rel.
    DATA temp15 LIKE sy-tabix.
    DATA lt_part TYPE zabapdoc_cl_adoc_docx_pkg=>ty_t_part.
    FIELD-SYMBOLS <temp25> LIKE LINE OF lt_part.
    DATA temp26 LIKE sy-tabix.
    lo_pkg = filled( ).

    " the logo: a new part, a relationship to it, and the picture shows it
    cl_abap_unit_assert=>assert_equals( exp = ltcl_data=>jpeg( )
                                        act = lo_pkg->get( `word/media/image_filled1.jpeg` ) ).
    lt_rel = lo_pkg->rels( `word/document.xml` ).
    temp15 = sy-tabix.
    READ TABLE lt_rel WITH KEY part = `word/media/image_filled1.jpeg` ASSIGNING <temp14>.
    sy-tabix = temp15.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    ls_rel = <temp14>.
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_tpl=>cs_rel-image
                                        act = ls_rel-type ).
    lt_part = lo_pkg->parts( ).
    temp26 = sy-tabix.
    READ TABLE lt_part WITH KEY name = `word/media/image_filled1.jpeg` ASSIGNING <temp25>.
    sy-tabix = temp26.
    IF sy-subrc <> 0.
      ASSERT 1 = 0.
    ENDIF.
    cl_abap_unit_assert=>assert_equals( exp = `image/jpeg`
                                        act = <temp25>-content_type ).
    cl_abap_unit_assert=>assert_char_cp( act = lo_pkg->get_text( `word/document.xml` )
                                         exp = |*Logo: *<a:blip r:embed="{ ls_rel-id }"/>*| ).

  ENDMETHOD.

  METHOD size_kept.

    DATA lv_xml TYPE string.
    lv_xml = filled( )->get_text( `word/document.xml` ).

    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = count( val = lv_xml
                                                     sub = `<wp:extent cx="190500" cy="190500"/>` ) ).

  ENDMETHOD.

  METHOD alternative_text_emptied.

    DATA lv_xml TYPE string.
    lv_xml = filled( )->get_text( `word/document.xml` ).

    cl_abap_unit_assert=>assert_char_np( act = lv_xml
                                         exp = `*{LOGO}*` ).
    cl_abap_unit_assert=>assert_char_np( act = lv_xml
                                         exp = `*{IMAGE}*` ).
    cl_abap_unit_assert=>assert_equals( exp = 3
                                        act = count( val = lv_xml
                                                     sub = `descr=""` ) ).

  ENDMETHOD.

  METHOD initial_removes.

    DATA lv_xml TYPE string.
    lv_xml = filled( )->get_text( `word/document.xml` ).

    " B-200 has no image: its paragraph has its text and no drawing
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<w:t xml:space="preserve">B-200 </w:t></w:r></w:p>*` ).

  ENDMETHOD.

  METHOD every_row_its_own.

    DATA lo_pkg TYPE REF TO zabapdoc_cl_adoc_docx_pkg.
    DATA lv_xml TYPE string.
    lo_pkg = filled( ).

    cl_abap_unit_assert=>assert_equals( exp = ltcl_data=>png( )
                                        act = lo_pkg->get( `word/media/image_filled1.png` ) ).
    cl_abap_unit_assert=>assert_equals( exp = ltcl_data=>jpeg( )
                                        act = lo_pkg->get( `word/media/image_filled2.jpeg` ) ).
    " the image of the template stays, as its relationship does
    cl_abap_unit_assert=>assert_true( lo_pkg->has( `word/media/image1.png` ) ).
    " the drawings of the rows have ids of their own
    lv_xml = lo_pkg->get_text( `word/document.xml` ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                         exp = `*<wp:docPr id="1" *<wp:docPr id="2" *<wp:docPr id="3" *` ).

  ENDMETHOD.

  METHOD type_by_first_bytes.

    DATA ls_data TYPE ltcl_data=>ty_s_images.
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp27 TYPE string_table.
    ls_data = ltcl_data=>images( ).
    ls_data-logo = `47494638396101000100`.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `image` )
                                                       data     = ls_data ).

    " a GIF is no image the class takes: the picture stays and is listed
    CLEAR temp27.
    INSERT `{LOGO}` INTO TABLE temp27.
    cl_abap_unit_assert=>assert_equals( exp = temp27
                                        act = lo_filled->missing( ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( lo_filled->document( ) )->get_text( `word/document.xml` )
        exp = `*descr="{LOGO}"*` ).

  ENDMETHOD.

  METHOD no_image_stays.

    " LOGO a text, IMAGE no component of an order: the pictures stay
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA lt_missing TYPE string_table.
    DATA temp29 TYPE string_table.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `image` )
                                                       data     = ltcl_data=>order( ) ).

    lt_missing = lo_filled->missing( ).
    SORT lt_missing.
    CLEAR temp29.
    INSERT `{IMAGE}` INTO TABLE temp29.
    INSERT `{LOGO}` INTO TABLE temp29.
    cl_abap_unit_assert=>assert_equals( exp = temp29
                                        act = lt_missing ).

  ENDMETHOD.

  METHOD drawing.

    result = |<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="1" name="a" descr="\{LOGO\}"/>|
          && |<a:graphic>{ graphic }</a:graphic></wp:inline></w:drawing></w:r></w:p>|.

  ENDMETHOD.

  METHOD other_forms_go.

    " an SVG with its PNG: Word shows the SVG, and that is the image of the template
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill(
        template = ltcl_data=>template( drawing( `<pic:cNvPr id="0" name="l.svg" descr="{LOGO}"/><a:blip r:embed="rId5"><a:grayscl/><a:extLst>`
                                              && `<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId6"/></a:ext>`
                                              && `</a:extLst></a:blip><a:srcRect/>` ) )
        data     = ltcl_data=>images( ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = replace( val  = drawing( `<pic:cNvPr id="0" name="l.svg" descr=""/><a:blip r:embed="rId1"><a:grayscl/></a:blip><a:srcRect/>` )
                       sub  = `{LOGO}`
                       with = `` )
        act = ltcl_data=>body( lo_filled->document( ) ) ).

  ENDMETHOD.

  METHOD linked_picture.

    " a picture that is a link to a file, alone or with a copy of it: the image goes in, the link goes
    DATA temp16 TYPE string_table.
    DATA temp31 LIKE temp16.
    DATA lv_blip LIKE LINE OF temp31.
      DATA lv_xml TYPE string.
    CLEAR temp16.
    INSERT `<a:blip r:link="rId5"/>` INTO TABLE temp16.
    INSERT `<a:blip cstate="print" r:embed="rId4" r:link="rId5"></a:blip>` INTO TABLE temp16.
    temp31 = temp16.
    LOOP AT temp31 INTO lv_blip.
      lv_xml = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( drawing( lv_blip ) )
                                                                       data     = ltcl_data=>images( ) )->document( ) ).
      cl_abap_unit_assert=>assert_char_cp( act = lv_xml
                                           exp = `*<a:blip r:embed="rId1"*` ).
      cl_abap_unit_assert=>assert_char_np( act = lv_xml
                                           exp = `*r:link*` ).
      cl_abap_unit_assert=>assert_equals( exp = 1
                                          act = count( val = lv_xml
                                                       sub = `r:embed` ) ).
    ENDLOOP.

  ENDMETHOD.

  METHOD no_picture.

    " a chart of that alternative text: the image has no place to go to
    DATA lo_filled TYPE REF TO zabapdoc_cl_adoc_docx_tpl.
    DATA temp32 TYPE string_table.
    lo_filled = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( drawing( `<c:chart r:id="rId7"/>` ) )
                                                       data     = ltcl_data=>images( ) ).

    CLEAR temp32.
    INSERT `{LOGO}` INTO TABLE temp32.
    cl_abap_unit_assert=>assert_equals( exp = temp32
                                        act = lo_filled->missing( ) ).
    cl_abap_unit_assert=>assert_equals( exp = drawing( `<c:chart r:id="rId7"/>` )
                                        act = ltcl_data=>body( lo_filled->document( ) ) ).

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
    METHODS empty_date_text FOR TESTING.
    METHODS time FOR TESTING.
    METHODS time_in_text FOR TESTING.
    METHODS date_and_time_in_numbers FOR TESTING.
    METHODS number FOR TESTING.
    METHODS amount FOR TESTING.
    METHODS amount_literal FOR TESTING.
    METHODS quantity FOR TESTING.
    METHODS unknown_format FOR TESTING.

ENDCLASS.


CLASS ltcl_formats IMPLEMENTATION.

  METHOD filled.

    DATA lv_body TYPE string.
    lv_body = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill(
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
    DATA lv_text TYPE string.
    lv_text = filled( `{DATE:date}` ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_date )
                                        act = lv_text ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_text
                                         exp = `*2026*` ).

  ENDMETHOD.

  METHOD date_in_text.

    DATA lv_date TYPE d VALUE `20270101`.
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_date )
                                        act = filled( `{DATUM:date}` ) ).

  ENDMETHOD.

  METHOD no_date.

    cl_abap_unit_assert=>assert_equals( exp = `{TEXT:date}`
                                        act = filled( `{TEXT:date}` ) ).

  ENDMETHOD.

  METHOD empty_date_text.

    " a text field without a date is as empty as a date field without one
    DATA ls_data TYPE ltcl_data=>ty_s_formats.
    DATA lv_body TYPE string.
    ls_data = ltcl_data=>formats( ).
    CLEAR: ls_data-date, ls_data-datum, ls_data-text.
    lv_body = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill(
                        template = ltcl_data=>template( `<w:p><w:r><w:t>[{DATE:date}] [{DATUM:date}] [{TEXT:date}]</w:t></w:r></w:p>` )
                        data     = ls_data )->document( ) ).

    cl_abap_unit_assert=>assert_char_cp( act = lv_body
                                         exp = `*>[] [] []<*` ).

  ENDMETHOD.

  METHOD time_in_text.

    TYPES:
      BEGIN OF ty_s_data,
        time  TYPE string,
        empty TYPE string,
        wrong TYPE string,
      END OF ty_s_data.
    DATA lv_time TYPE t VALUE `143005`.

    " a text that is a time, one that is empty and one that is none
    DATA temp34 TYPE ty_s_data.
    DATA lv_body TYPE string.
    CLEAR temp34.
    temp34-time = `143005`.
    temp34-wrong = `noon`.
    lv_body = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill(
                        template = ltcl_data=>template( ltcl_repeat=>p( `[{TIME:time}] [{EMPTY:time}] [{WRONG:time}]` ) )
                        data     = temp34 )->document( ) ).

    cl_abap_unit_assert=>assert_char_cp(
        act = lv_body
        exp = |*>[{ zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_time ) }] [] [\{WRONG:time\}]<*| ).

  ENDMETHOD.

  METHOD date_and_time_in_numbers.

    TYPES:
      BEGIN OF ty_s_data,
        date TYPE i,
        time TYPE i,
        none TYPE i,
      END OF ty_s_data.
    DATA lv_date TYPE d VALUE `20261216`.
    DATA lv_time TYPE t VALUE `143005`.

    " the digits are the date and the time, not a number of days and of seconds
    DATA temp35 TYPE ty_s_data.
    DATA lv_body TYPE string.
    DATA lv_shown_date TYPE string.
    DATA lv_shown_time TYPE string.
    CLEAR temp35.
    temp35-date = 20261216.
    temp35-time = 143005.
    lv_body = ltcl_data=>body( zabapdoc_cl_adoc_docx_tpl=>fill(
                        template = ltcl_data=>template( ltcl_repeat=>p( `[{DATE:date}] [{TIME:time}] [{NONE:date}]` ) )
                        data     = temp35 )->document( ) ).

    lv_shown_date = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_date ).
    lv_shown_time = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_time ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_body
                                         exp = |*>[{ lv_shown_date }] [{ lv_shown_time }] []<*| ).

  ENDMETHOD.

  METHOD time.

    DATA lv_time TYPE t VALUE `143005`.
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( lv_time )
                                        act = filled( `{TIME:time}` ) ).

  ENDMETHOD.

  METHOD number.

    DATA ls_data TYPE ltcl_data=>ty_s_formats.
    ls_data = ltcl_data=>formats( ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = ls_data-rate
                                                                                                    decimals = 2 )
                                        act = filled( `{RATE:number:2}` ) ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_data-rate )
                                        act = filled( `{RATE:number}` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `{RATE:number:x}`
                                        act = filled( `{RATE:number:x}` ) ).

  ENDMETHOD.

  METHOD amount.

    DATA ls_data TYPE ltcl_data=>ty_s_formats.
    DATA lv_text TYPE string.
    ls_data = ltcl_data=>formats( ).
    lv_text = filled( `{NETWR:amount:WAERS}` ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = ls_data-netwr
                                                                                                    currency = `EUR` ) && ` EUR`
                                        act = lv_text ).
    cl_abap_unit_assert=>assert_char_cp( act = lv_text
                                         exp = `*234*50 EUR` ).

  ENDMETHOD.

  METHOD amount_literal.

    DATA ls_data TYPE ltcl_data=>ty_s_formats.
    ls_data = ltcl_data=>formats( ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = ls_data-netwr
                                                                                                    currency = `USD` ) && ` USD`
                                        act = filled( `{NETWR:amount:USD}` ) ).

  ENDMETHOD.

  METHOD quantity.

    DATA ls_data TYPE ltcl_data=>ty_s_formats.
    ls_data = ltcl_data=>formats( ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val  = ls_data-menge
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
    METHODS every_paragraph FOR TESTING.
    METHODS not_across_a_tab FOR TESTING.
    METHODS across_a_bookmark FOR TESTING.
    METHODS not_across_parents FOR TESTING.
    METHODS not_a_placeholder FOR TESTING.
    METHODS other_prefix FOR TESTING.
    METHODS placeholder_syntax FOR TESTING.

ENDCLASS.


CLASS ltcl_join IMPLEMENTATION.

  METHOD document.

    result = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( name ) )->get_text( `word/document.xml` ).

  ENDMETHOD.

  METHOD body.

    result = |<w:document { c_ns }><w:body>{ val }</w:body></w:document>|.

  ENDMETHOD.

  METHOD split_found_as_one.

    DATA lv_xml TYPE string.
    DATA lv_joined TYPE string.
    DATA lv_second TYPE string.
    lv_xml = document( `split` ).

    lv_joined = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ).

    " the placeholder in the first run, with its formatting; the comma stays in
    " the last one; the proofing marks between the pieces went
    cl_abap_unit_assert=>assert_equals(
        exp = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Dear {NAME}</w:t></w:r>`
           && `<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t xml:space="preserve">,</w:t></w:r></w:p>`
        act = substring_before( val = substring_after( val = lv_joined
                                                       sub = `<w:body>` )
                                sub = `<w:p><w:r><w:rPr><w:i/>` ) ).
    " the paragraph without a placeholder: byte for byte, and so all behind it
    lv_second = `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Thank you </w:t></w:r>`.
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

    DATA temp18 TYPE string_table.
    DATA temp36 LIKE temp18.
    DATA lv_name LIKE LINE OF temp36.
      DATA lv_xml TYPE string.
    CLEAR temp18.
    INSERT `placeholder` INTO TABLE temp18.
    INSERT `table-row` INTO TABLE temp18.
    temp36 = temp18.
    LOOP AT temp36 INTO lv_name.
      lv_xml = document( lv_name ).
      cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                          act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml )
                                          msg = lv_name ).
    ENDLOOP.

  ENDMETHOD.

  METHOD rest_stays_in_last_run.

    DATA lv_xml TYPE string.
    lv_xml = body( `<w:p><w:r w:rsidR="00A1"><w:t>{CUS</w:t></w:r><w:r><w:t>TOMER-</w:t></w:r>`
                      && `<w:r><w:rPr><w:i/></w:rPr><w:lastRenderedPageBreak/><w:t>NAME} and more</w:t></w:r></w:p>` ).

    cl_abap_unit_assert=>assert_equals(
        exp = body( `<w:p><w:r w:rsidR="00A1"><w:t xml:space="preserve">{CUSTOMER-NAME}</w:t></w:r>`
                 && `<w:r><w:rPr><w:i/></w:rPr><w:lastRenderedPageBreak/><w:t xml:space="preserve"> and more</w:t></w:r></w:p>` )
        act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD two_placeholders.

    DATA lv_xml TYPE string.
    lv_xml = body( `<w:p><w:r><w:t>{A</w:t></w:r><w:r><w:t>} {</w:t></w:r><w:proofErr w:type="spellStart"/>`
                      && `<w:r><w:t>B}</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>` ).

    cl_abap_unit_assert=>assert_equals(
        exp = body( `<w:p><w:r><w:t xml:space="preserve">{A}</w:t></w:r><w:r><w:t xml:space="preserve"> {B}</w:t></w:r>`
                 && `<w:proofErr w:type="spellEnd"/></w:p>` )
        act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD every_paragraph.

    " the paragraphs are joined one by one: those of the body, of a cell and of
    " a text box inside a paragraph, and what stands between them stays
    DATA lv_split TYPE string.
    DATA lv_whole TYPE string.
    DATA lv_box TYPE string.
    lv_split = `<w:r><w:t>{NA</w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:t>ME}</w:t></w:r>`.
    lv_whole = `<w:r><w:t xml:space="preserve">{NAME}</w:t></w:r>`.
    lv_box = `<w:r><w:pict><w:txbxContent><w:p>#</w:p></w:txbxContent></w:pict></w:r>`.

    cl_abap_unit_assert=>assert_equals(
        exp = body( |<w:p>{ lv_whole }</w:p><w:p/><w:tbl><w:tr><w:tc><w:p>{ lv_whole }</w:p></w:tc></w:tr></w:tbl>|
                 && |<w:p>{ replace( val = lv_box sub = `#` with = lv_whole ) }{ lv_whole }</w:p><w:sectPr/>| )
        act = zabapdoc_cl_adoc_docx_tpl=>join(
                  body( |<w:p>{ lv_split }</w:p><w:p/><w:tbl><w:tr><w:tc><w:p>{ lv_split }</w:p></w:tc></w:tr></w:tbl>|
                     && |<w:p>{ replace( val = lv_box sub = `#` with = lv_split ) }{ lv_split }</w:p><w:sectPr/>| ) ) ).

  ENDMETHOD.

  METHOD not_across_a_tab.

    DATA lv_xml TYPE string.
    lv_xml = body( `<w:p><w:r><w:t>{NA</w:t></w:r><w:r><w:tab/><w:t>ME}</w:t></w:r></w:p>`
                      && `<w:p><w:r><w:t>{NA</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>ME}</w:t></w:r></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                        act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD across_a_bookmark.

    " Word leaves the bookmark _GoBack where the last edit was; a comment stands so as well
    cl_abap_unit_assert=>assert_equals(
        exp = body( `<w:p><w:r><w:t xml:space="preserve">Dear {NAME}</w:t></w:r><w:bookmarkStart w:id="0" w:name="_GoBack"/>`
                 && `<w:bookmarkEnd w:id="0"/><w:commentRangeStart w:id="4"/>`
                 && `<w:r><w:t xml:space="preserve">, hello</w:t></w:r><w:commentRangeEnd w:id="4"/></w:p>` )
        act = zabapdoc_cl_adoc_docx_tpl=>join(
                  body( `<w:p><w:r><w:t>Dear {NA</w:t></w:r><w:bookmarkStart w:id="0" w:name="_GoBack"/>`
                     && `<w:bookmarkEnd w:id="0"/><w:r><w:t>M</w:t></w:r><w:commentRangeStart w:id="4"/>`
                     && `<w:r><w:t>E}, hello</w:t></w:r><w:commentRangeEnd w:id="4"/></w:p>` ) ) ).
    " one that starts before the placeholder and ends behind it stays where it is
    cl_abap_unit_assert=>assert_equals(
        exp = body( `<w:p><w:bookmarkStart w:id="1" w:name="a"/><w:r><w:t xml:space="preserve">{NAME}</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>` )
        act = zabapdoc_cl_adoc_docx_tpl=>join(
                  body( `<w:p><w:bookmarkStart w:id="1" w:name="a"/><w:r><w:t>{NA</w:t></w:r>`
                     && `<w:r><w:t>ME}</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>` ) ) ).

  ENDMETHOD.

  METHOD not_across_parents.

    DATA lv_xml TYPE string.
    lv_xml = body( `<w:p><w:r><w:t>{NA</w:t></w:r><w:hyperlink r:id="rId1"><w:r><w:t>ME}</w:t></w:r></w:hyperlink></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                        act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD not_a_placeholder.

    DATA lv_xml TYPE string.
    lv_xml = body( `<w:p><w:r><w:t>{ not</w:t></w:r><w:r><w:t> one }</w:t></w:r>`
                      && `<w:r><w:t>{NA</w:t></w:r><w:r><w:t>ME</w:t></w:r></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = lv_xml
                                        act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD other_prefix.

    DATA lv_xml TYPE string.
    lv_xml = `<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body>`
                && `<x:p><x:r><x:t>{#T_</x:t></x:r><x:r><x:t>ITEMS}</x:t></x:r></x:p></x:body></x:document>`.

    cl_abap_unit_assert=>assert_equals(
        exp = `<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body>`
           && `<x:p><x:r><x:t xml:space="preserve">{#T_ITEMS}</x:t></x:r></x:p></x:body></x:document>`
        act = zabapdoc_cl_adoc_docx_tpl=>join( lv_xml ) ).

  ENDMETHOD.

  METHOD placeholder_syntax.

    DATA temp20 TYPE string_table.
    DATA temp37 LIKE temp20.
    DATA lv_yes LIKE LINE OF temp37.
    DATA temp22 TYPE string_table.
    DATA temp38 LIKE temp22.
    DATA lv_no LIKE LINE OF temp38.
    CLEAR temp20.
    INSERT `{NAME}` INTO TABLE temp20.
    INSERT `{CUSTOMER-NAME}` INTO TABLE temp20.
    INSERT `{#T_ITEMS}` INTO TABLE temp20.
    INSERT `{/T_ITEMS}` INTO TABLE temp20.
    INSERT `{?NOTE}` INTO TABLE temp20.
    INSERT `{!NOTE}` INTO TABLE temp20.
    INSERT `{NETWR:amount:WAERS}` INTO TABLE temp20.
    INSERT `{RATE:number:2}` INTO TABLE temp20.
    INSERT `{_A1}` INTO TABLE temp20.
    temp37 = temp20.
    LOOP AT temp37 INTO lv_yes.
      cl_abap_unit_assert=>assert_true( act = zabapdoc_cl_adoc_docx_tpl=>is_placeholder( lv_yes )
                                        msg = lv_yes ).
    ENDLOOP.
    CLEAR temp22.
    INSERT `{}` INTO TABLE temp22.
    INSERT `{ NAME}` INTO TABLE temp22.
    INSERT `{1A}` INTO TABLE temp22.
    INSERT `{#}` INTO TABLE temp22.
    INSERT `{NA ME}` INTO TABLE temp22.
    INSERT `{A:b c}` INTO TABLE temp22.
    INSERT `NAME` INTO TABLE temp22.
    INSERT `{A` INTO TABLE temp22.
    INSERT `{##A}` INTO TABLE temp22.
    INSERT `{A&amp;}` INTO TABLE temp22.
    temp38 = temp22.
    LOOP AT temp38 INTO lv_no.
      cl_abap_unit_assert=>assert_false( act = zabapdoc_cl_adoc_docx_tpl=>is_placeholder( lv_no )
                                         msg = lv_no ).
    ENDLOOP.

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
      ty_t_document TYPE STANDARD TABLE OF ty_s_document WITH DEFAULT KEY.

    CLASS-METHODS documents
      RETURNING
        VALUE(result) TYPE ty_t_document.

  PRIVATE SECTION.

    METHODS every_document_fills FOR TESTING.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    DATA temp39 TYPE ltcl_output=>ty_s_document.
    DATA temp24 TYPE string_table.
    DATA ls_formats TYPE ltcl_data=>ty_s_formats.
    DATA lv_date TYPE string.
    DATA lv_time TYPE string.
    DATA lv_amount TYPE string.
    DATA lv_quantity TYPE string.
    DATA lv_rate TYPE string.
    DATA lv_template TYPE xstring.
    DATA temp40 TYPE ltcl_output=>ty_s_document.
    DATA temp26 TYPE string_table.
    DATA temp9 LIKE LINE OF temp26.
    DATA temp10 LIKE LINE OF temp26.
    DATA temp41 TYPE ltcl_output=>ty_s_document.
    DATA temp28 TYPE string_table.
    DATA temp42 TYPE string_table.
    DATA temp30 TYPE string_table.
    DATA lv_repeat TYPE string.
    DATA temp44 TYPE ltcl_output=>ty_s_document.
    DATA temp32 TYPE string_table.
    DATA lv_nested TYPE string.
    DATA temp45 TYPE ltcl_output=>ty_s_document.
    DATA temp34 TYPE string_table.
    DATA temp46 TYPE string_table.
    DATA lv_conditions TYPE string.
    DATA temp48 TYPE ltcl_output=>ty_s_document.
    DATA temp36 TYPE string_table.
    DATA ls_order TYPE ltcl_data=>ty_s_order.
    DATA lv_beside TYPE string.
    DATA temp49 TYPE ltcl_output=>ty_s_document.
    DATA temp38 TYPE string_table.
    DATA temp50 TYPE ltcl_output=>ty_s_document.
    DATA temp47 TYPE string_table.
    DATA temp51 TYPE ltcl_output=>ty_s_document.
    DATA temp56 TYPE string_table.
    DATA temp52 TYPE string_table.
    DATA lv_word LIKE LINE OF temp52.
      DATA temp53 TYPE ltcl_output=>ty_s_document.
    DATA temp54 TYPE ltcl_output=>ty_s_document.
    DATA temp58 TYPE string_table.
    CLEAR temp39.
    temp39-name = `tpl-values`.
    temp39-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `values` ) data = ltcl_data=>values( ) )->document( ).
    CLEAR temp24.
    INSERT `Order 0000004711 for Example AG` INTO TABLE temp24.
    INSERT `Dear ACME GmbH, Terms & conditions <apply>` INTO TABLE temp24.
    INSERT `Main Street 1\nExample Town` INTO TABLE temp24.
    INSERT `` INTO TABLE temp24.
    temp39-text = temp24.
    INSERT temp39 INTO TABLE result.
    " the expected text in pieces: the downport writes an expression on one line
    ls_formats = ltcl_data=>formats( ).
    lv_date = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_formats-date ).
    lv_time = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( ls_formats-time ).
    lv_amount = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = ls_formats-netwr
                                                                            currency = `EUR` ).
    lv_quantity = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val  = ls_formats-menge
                                                                              unit = `KG` ).
    lv_rate = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val      = ls_formats-rate
                                                                          decimals = 2 ).
    lv_template = ltcl_data=>template( `<w:p><w:r><w:t>{DATE:date} {TIME:time}</w:t></w:r></w:p>`
                                          && `<w:p><w:r><w:t>{NETWR:amount:WAERS} {MENGE:quantity:MEINS}</w:t></w:r></w:p>`
                                          && `<w:p><w:r><w:t>{RATE:number:2}</w:t></w:r></w:p>` ).
    CLEAR temp40.
    temp40-name = `tpl-formats`.
    temp40-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = lv_template data = ls_formats )->document( ).
    CLEAR temp26.
    temp9 = |{ lv_date } { lv_time }|.
    INSERT temp9 INTO TABLE temp26.
    temp10 = |{ lv_amount } EUR { lv_quantity } KG|.
    INSERT temp10 INTO TABLE temp26.
    INSERT lv_rate INTO TABLE temp26.
    temp40-text = temp26.
    INSERT temp40 INTO TABLE result.
    CLEAR temp41.
    temp41-name = `tpl-table-row`.
    temp41-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `table-row` ) data = ltcl_data=>order( ) )->document( ).
    CLEAR temp28.
    INSERT `Delivery note DN-2027-001` INTO TABLE temp28.
    INSERT `| Item | Material | Quantity |` INTO TABLE temp28.
    INSERT `| 000010 | A-100 | 3 |` INTO TABLE temp28.
    INSERT `| 000020 | B-200 | 7 |` INTO TABLE temp28.
    INSERT `ACME GmbH` INTO TABLE temp28.
    temp41-text = temp28.
    INSERT temp41 INTO TABLE result.
    CLEAR temp42.
    INSERT `{MATNR}` INTO TABLE temp42.
    INSERT `{MENGE}` INTO TABLE temp42.
    CLEAR temp30.
    INSERT `{#T_NONE}{MATNR}{/T_NONE}` INTO TABLE temp30.
    lv_repeat = ltcl_repeat=>p( `Items: {#T_ITEMS}{MATNR}, {/T_ITEMS}end` )
                   && ltcl_repeat=>p( `{#T_ITEMS}` ) && ltcl_repeat=>p( `{POSNR} {MATNR}` ) && ltcl_repeat=>p( `{/T_ITEMS}` )
                   && ltcl_repeat=>p( `{#T_ITEMS}` ) && ltcl_repeat=>table( temp42 )
                   && ltcl_repeat=>p( `{/T_ITEMS}` )
                   && ltcl_repeat=>p( `{#T_NONE}` ) && ltcl_repeat=>p( `{MATNR}` ) && ltcl_repeat=>p( `{/T_NONE}` )
                   && ltcl_repeat=>table( temp30 )
                   && ltcl_repeat=>p( `End` ).
    CLEAR temp44.
    temp44-name = `tpl-repeat`.
    temp44-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_repeat ) data = ltcl_data=>order( ) )->document( ).
    CLEAR temp32.
    INSERT `Items: A-100, B-200, end` INTO TABLE temp32.
    INSERT `000010 A-100` INTO TABLE temp32.
    INSERT `000020 B-200` INTO TABLE temp32.
    INSERT `| A-100 |` INTO TABLE temp32.
    INSERT `| 3 |` INTO TABLE temp32.
    INSERT `| B-200 |` INTO TABLE temp32.
    INSERT `| 7 |` INTO TABLE temp32.
    INSERT `|  |` INTO TABLE temp32.
    INSERT `End` INTO TABLE temp32.
    temp44-text = temp32.
    INSERT temp44 INTO TABLE result.
    lv_nested = ltcl_repeat=>p( `Delivery for {NAME}` )
                   && `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>`
                   && `<w:tr><w:tc>` && ltcl_repeat=>p( `{#T_ITEMS}{MATNR}` ) && `</w:tc>`
                   && `<w:tc>` && ltcl_repeat=>p( `{#T_SERIALS}{SERNR} {/T_SERIALS}{/T_ITEMS}` ) && `</w:tc></w:tr></w:tbl>`
                   && ltcl_repeat=>p( `{#T_ITEMS}` ) && ltcl_repeat=>p( `{MATNR}:` )
                   && ltcl_repeat=>p( `{#T_SERIALS}` ) && ltcl_repeat=>p( `- {SERNR}` ) && ltcl_repeat=>p( `{/T_SERIALS}` )
                   && ltcl_repeat=>p( `{/T_ITEMS}` ).
    CLEAR temp45.
    temp45-name = `tpl-nested`.
    temp45-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_nested ) data = ltcl_data=>delivery( ) )->document( ).
    CLEAR temp34.
    INSERT `Delivery for Example AG` INTO TABLE temp34.
    INSERT `| A-100 | S1 S2  |` INTO TABLE temp34.
    INSERT `| B-200 |  |` INTO TABLE temp34.
    INSERT `| C-300 | S3  |` INTO TABLE temp34.
    INSERT `A-100:` INTO TABLE temp34.
    INSERT `- S1` INTO TABLE temp34.
    INSERT `- S2` INTO TABLE temp34.
    INSERT `B-200:` INTO TABLE temp34.
    INSERT `C-300:` INTO TABLE temp34.
    INSERT `- S3` INTO TABLE temp34.
    temp45-text = temp34.
    INSERT temp45 INTO TABLE result.
    CLEAR temp46.
    INSERT `{?NAME}Customer {NAME}{/NAME}` INTO TABLE temp46.
    lv_conditions = ltcl_repeat=>p( `To {?NAME}{NAME}{/NAME}{!NAME}nobody{/NAME}.` )
                       && ltcl_repeat=>table( temp46 )
                       && `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>`
                       && `<w:tr><w:tc>` && ltcl_repeat=>p( `Total` ) && `</w:tc></w:tr>`
                       && `<w:tr><w:tc>` && ltcl_repeat=>p( `{?T_NONE}` ) && ltcl_repeat=>p( `Items` )
                       && ltcl_repeat=>p( `{/T_NONE}` ) && `</w:tc></w:tr></w:tbl>`
                       && ltcl_repeat=>p( `{!T_NONE}` ) && ltcl_repeat=>p( `No other items.` ) && ltcl_repeat=>p( `{/T_NONE}` ).
    CLEAR temp48.
    temp48-name = `tpl-conditions`.
    temp48-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_conditions ) data = ltcl_data=>order( ) )->document( ).
    CLEAR temp36.
    INSERT `To ACME GmbH.` INTO TABLE temp36.
    INSERT `| Customer ACME GmbH |` INTO TABLE temp36.
    INSERT `| Total |` INTO TABLE temp36.
    INSERT `No other items.` INTO TABLE temp36.
    temp48-text = temp36.
    INSERT temp48 INTO TABLE result.
    " what stands beside the text: a section that ends in a marker, a bookmark
    " that ends in a row that goes, a bound content control, a tab in a value
    ls_order = ltcl_data=>order( ).
    ls_order-name = |ACME\tGmbH|.
    lv_beside = `<w:p><w:bookmarkStart w:id="0" w:name="all"/><w:r><w:t>{NA</w:t></w:r><w:bookmarkStart w:id="1" w:name="_GoBack"/>`
                   && `<w:bookmarkEnd w:id="1"/><w:r><w:t>ME}</w:t></w:r></w:p>`
                   && `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>`
                   && `<w:tr><w:tc>` && ltcl_repeat=>p( `{#T_ITEMS}{POSNR}` ) && `</w:tc></w:tr>`
                   && `<w:tr><w:tc>` && ltcl_repeat=>p( `{MATNR}{/T_ITEMS}` ) && `</w:tc></w:tr>`
                   && `<w:tr><w:tc><w:p><w:r><w:t>{#T_NONE}</w:t></w:r></w:p><w:p><w:r><w:t>{/T_NONE}</w:t></w:r>`
                   && `<w:bookmarkEnd w:id="0"/></w:p></w:tc></w:tr></w:tbl>`
                   && ltcl_repeat=>p( `{?NAME}` ) && ltcl_repeat=>p( `Landscape` )
                   && `<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr></w:pPr>`
                   && `<w:r><w:t>{/NAME}</w:t></w:r></w:p>`
                   && `<w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:showingPlcHdr/><w:dataBinding w:xpath="/a" w:storeItemID="{0}"/><w:text/></w:sdtPr>`
                   && `<w:sdtContent><w:r><w:t>{NUMBER}</w:t></w:r></w:sdtContent></w:sdt></w:p>`.
    " python-docx reads no text of a content control: the last paragraph is empty for it
    CLEAR temp49.
    temp49-name = `tpl-beside`.
    temp49-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_data=>template( lv_beside ) data = ls_order )->document( ).
    CLEAR temp38.
    INSERT `ACME\tGmbH` INTO TABLE temp38.
    INSERT `| 000010 |` INTO TABLE temp38.
    INSERT `| A-100 |` INTO TABLE temp38.
    INSERT `| 000020 |` INTO TABLE temp38.
    INSERT `| B-200 |` INTO TABLE temp38.
    INSERT `Landscape` INTO TABLE temp38.
    INSERT `` INTO TABLE temp38.
    INSERT `` INTO TABLE temp38.
    temp49-text = temp38.
    INSERT temp49 INTO TABLE result.
    CLEAR temp50.
    temp50-name = `tpl-picture-bookmark`.
    temp50-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `picture-bookmark` ) data = ltcl_data=>order( ) )->document( ).
    CLEAR temp47.
    INSERT `Items` INTO TABLE temp47.
    INSERT `A-100` INTO TABLE temp47.
    INSERT `B-200` INTO TABLE temp47.
    INSERT `End` INTO TABLE temp47.
    temp50-text = temp47.
    INSERT temp50 INTO TABLE result.
    CLEAR temp51.
    temp51-name = `tpl-image`.
    temp51-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `image` ) data = ltcl_data=>images( ) )->document( ).
    CLEAR temp56.
    INSERT `Logo: ` INTO TABLE temp56.
    INSERT `A-100 ` INTO TABLE temp56.
    INSERT `B-200 ` INTO TABLE temp56.
    INSERT `C-300 ` INTO TABLE temp56.
    INSERT `End` INTO TABLE temp56.
    temp51-text = temp56.
    INSERT temp51 INTO TABLE result.
    " the templates saved by Word, filled: for the schemas and LibreOffice
    temp52 = ltcl_files=>word_names( ).
    LOOP AT temp52 INTO lv_word.
      CLEAR temp53.
      temp53-name = |tpl-word-{ lv_word }|.
      temp53-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>word( lv_word ) data = ltcl_data=>all( ) )->document( ).
      INSERT temp53 INTO TABLE result.
    ENDLOOP.
    CLEAR temp54.
    temp54-name = `tpl-split`.
    temp54-docx = zabapdoc_cl_adoc_docx_tpl=>fill( template = ltcl_files=>docx( `split` ) data = ltcl_data=>values( ) )->document( ).
    CLEAR temp58.
    INSERT `Dear ACME GmbH,` INTO TABLE temp58.
    INSERT `Thank you for your order.` INTO TABLE temp58.
    temp54-text = temp58.
    INSERT temp54 INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_fills.

    DATA temp55 TYPE ltcl_output=>ty_t_document.
    DATA ls_document LIKE LINE OF temp55.
    temp55 = documents( ).
    LOOP AT temp55 INTO ls_document.
      cl_abap_unit_assert=>assert_char_np( act = zabapdoc_cl_adoc_docx_pkg=>load( ls_document-docx )->get_text( `word/document.xml` )
                                           exp = `*{NAME}*`
                                           msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
