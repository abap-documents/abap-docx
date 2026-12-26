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
    result = zabapdoc_cl_adoc_docx_context=>conv_decode_x_base64( lv_base64 ).

  ENDMETHOD.

  METHOD word_names.

    DATA(lv_names) = word_base64( `*` ).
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


CLASS ltcl_paragraphs DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    "! A reader of a document of one part with the body given
    CLASS-METHODS reader
      IMPORTING
        !body         TYPE string
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_reader.

    METHODS paragraphs FOR TESTING.
    METHODS text FOR TESTING.
    METHODS default_style FOR TESTING.
    METHODS without_styles FOR TESTING.
    METHODS no_document FOR TESTING.
    METHODS tab_stops FOR TESTING.
    METHODS revisions FOR TESTING.
    METHODS no_break_hyphen FOR TESTING.
    METHODS word_files FOR TESTING.

ENDCLASS.


CLASS ltcl_paragraphs IMPLEMENTATION.

  METHOD paragraphs.

    DATA(lt_paragraph) = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `read` ) )->paragraphs( ).

    " the paragraphs of the body; the text box, the table and the paragraph in it are none
    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph(
                  ( text = `Delivery note` style = `Title` )
                  ( text = `ACME GmbH` style = `heading 1` )
                  ( text = |Name:\tExample AG\nMain Street 1 & 2| style = `Normal` )
                  ( text = `See the site.` style = `Normal` )
                  ( text = `Regards` style = `heading 2` )
                  ( text = `` style = `Normal` ) )
        act = lt_paragraph ).

  ENDMETHOD.

  METHOD text.

    cl_abap_unit_assert=>assert_equals(
        exp = |Delivery note\nACME GmbH\nName:\tExample AG\nMain Street 1 & 2\nSee the site.\nRegards\n|
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `read` ) )->text( ) ).

  ENDMETHOD.

  METHOD default_style.

    " a paragraph without a style has the default paragraph style
    DATA(lt_paragraph) = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `read` ) )->paragraphs( ).
    cl_abap_unit_assert=>assert_equals( exp = `Normal`
                                        act = lt_paragraph[ 3 ]-style ).

  ENDMETHOD.

  METHOD without_styles.

    " no styles.xml: no name of a style
    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_paragraph( ( text = `Dear {NAME},` )
                                                                   ( text = `Thank you for your order.` ) )
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `placeholder` ) )->paragraphs( ) ).

  ENDMETHOD.

  METHOD no_document.

    TRY.
        zabapdoc_cl_adoc_docx_reader=>load( zabapdoc_cl_adoc_docx_context=>zip_pack( VALUE #(
            ( name    = `[Content_Types].xml`
              content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( `<Types/>` ) ) ) ) ).
        cl_abap_unit_assert=>fail( `no exception for a package without a main document` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*main document*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD reader.

    DATA(lv_types) = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
                  && `<Default Extension="xml" ContentType="application/xml"/></Types>`.
    DATA(lv_rels) = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    DATA(lv_document) = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>`
                     && body && `</w:body></w:document>`.
    result = zabapdoc_cl_adoc_docx_reader=>load( zabapdoc_cl_adoc_docx_context=>zip_pack( VALUE #(
        ( name    = `[Content_Types].xml`
          content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_types ) )
        ( name    = `_rels/.rels`
          content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_rels ) )
        ( name    = `word/document.xml`
          content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_document ) ) ) ) ).

  ENDMETHOD.

  METHOD revisions.

    " deleted: neither its text nor its tab nor its break; moved: once, where it is now
    DATA(lo_reader) = reader( `<w:p><w:r><w:t>one</w:t></w:r>`
                           && `<w:del w:id="1" w:author="a"><w:r><w:delText>two</w:delText><w:tab/><w:br/></w:r></w:del>`
                           && `<w:ins w:id="2" w:author="a"><w:r><w:t> three</w:t></w:r></w:ins>`
                           && `<w:moveFrom w:id="3" w:author="a"><w:r><w:t> four</w:t></w:r></w:moveFrom></w:p>`
                           && `<w:p><w:moveTo w:id="4" w:author="a"><w:r><w:t>four</w:t></w:r></w:moveTo></w:p>` ).

    cl_abap_unit_assert=>assert_equals( exp = |one three\nfour|
                                        act = lo_reader->text( ) ).

  ENDMETHOD.

  METHOD no_break_hyphen.

    cl_abap_unit_assert=>assert_equals(
        exp = `DN-2027`
        act = reader( `<w:p><w:r><w:t>DN</w:t><w:noBreakHyphen/><w:t>2027</w:t></w:r></w:p>` )->text( ) ).

  ENDMETHOD.

  METHOD tab_stops.

    " the tab stops of a paragraph (w:pPr/w:tabs/w:tab) are no tab characters of its text
    DATA(lo_reader) = reader(
        `<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4536"/><w:tab w:val="right" w:pos="9072"/></w:tabs></w:pPr>`
        && `<w:r><w:t>Left</w:t><w:tab/><w:t>Right</w:t></w:r></w:p>`
        && `<w:tbl><w:tr><w:tc><w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>`
        && `<w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` ).

    cl_abap_unit_assert=>assert_equals( exp = |Left\tRight|
                                        act = lo_reader->text( ) ).
    DATA(lt_table) = lo_reader->tables( ).
    cl_abap_unit_assert=>assert_equals( exp = `Cell`
                                        act = lt_table[ 1 ][ 1 ][ 1 ] ).

  ENDMETHOD.

  METHOD word_files.

    " the document saved by Word for reading (test/README.md) - when it is there
    DATA(lt_name) = ltcl_files=>word_names( ).
    IF NOT line_exists( lt_name[ table_line = `read` ] ).
      RETURN.
    ENDIF.
    DATA(lt_paragraph) = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>word( `read` ) )->paragraphs( ).
    cl_abap_unit_assert=>assert_equals( exp = `Title`
                                        act = lt_paragraph[ 1 ]-style ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_tables DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    METHODS merged_cells FOR TESTING.
    METHODS none FOR TESTING.
    METHODS filled_template FOR TESTING.

ENDCLASS.


CLASS ltcl_tables IMPLEMENTATION.

  METHOD merged_cells.

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_tables(
                  ( VALUE #( ( VALUE #( ( `Item and material` ) ( `` ) ( `Quantity` ) ) )
                             ( VALUE #( ( `10` ) ( `A-100` ) ( `3` ) ) )
                             ( VALUE #( ( `` ) ( `B-200` ) ( |7\npieces| ) ) ) ) ) )
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `read` ) )->tables( ) ).

  ENDMETHOD.

  METHOD none.

    cl_abap_unit_assert=>assert_initial( zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `placeholder` ) )->tables( ) ).

  ENDMETHOD.

  METHOD filled_template.

    TYPES: BEGIN OF ty_s_item,
             posnr TYPE string,
             matnr TYPE string,
             menge TYPE string,
           END OF ty_s_item,
           ty_t_item TYPE STANDARD TABLE OF ty_s_item WITH EMPTY KEY,
           BEGIN OF ty_s_data,
             number  TYPE string,
             t_items TYPE ty_t_item,
           END OF ty_s_data.

    " what fill( ) wrote is read back as it was meant
    DATA(lv_docx) = zabapdoc_cl_adoc_docx=>fill(
                        template = ltcl_files=>docx( `table-row` )
                        data     = VALUE ty_s_data( number  = `1`
                                                    t_items = VALUE #( ( posnr = `10` matnr = `A-100` menge = `3` ) ) ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_tables(
                  ( VALUE #( ( VALUE #( ( `Item` ) ( `Material` ) ( `Quantity` ) ) )
                             ( VALUE #( ( `10` ) ( `A-100` ) ( `3` ) ) ) ) ) )
        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->tables( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_placeholders DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PRIVATE SECTION.

    METHODS split_and_formats FOR TESTING.
    METHODS every_part FOR TESTING.
    METHODS repeat_and_images FOR TESTING.
    METHODS nested_and_conditions FOR TESTING.
    METHODS none FOR TESTING.

ENDCLASS.


CLASS ltcl_placeholders IMPLEMENTATION.

  METHOD split_and_formats.

    " the placeholder of split.docx stands in three runs: it is found as one
    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_placeholder( ( name = `NAME` kind = `value` ) )
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `split` ) )->placeholders( ) ).

  ENDMETHOD.

  METHOD every_part.

    " body, footnote, header and footer; the text box is in the body
    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_placeholder( ( name = `NUMBER`        kind = `value` )
                                                                     ( name = `CUSTOMER-NAME` kind = `value` )
                                                                     ( name = `NAME`          kind = `value` )
                                                                     ( name = `NOTE`          kind = `value` )
                                                                     ( name = `ADDRESS`       kind = `value` ) )
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `values` ) )->placeholders( ) ).

  ENDMETHOD.

  METHOD repeat_and_images.

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_placeholder( ( name = `LOGO`    kind = `image` )
                                                                     ( name = `T_ITEMS` kind = `repeat` )
                                                                     ( name = `MATNR`   kind = `value` table = `T_ITEMS` )
                                                                     ( name = `IMAGE`   kind = `image` table = `T_ITEMS` ) )
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `image` ) )->placeholders( ) ).

  ENDMETHOD.

  METHOD nested_and_conditions.

    DATA(lv_ct) = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
               && `<Default Extension="xml" ContentType="application/xml"/></Types>`.
    DATA(lv_rels) = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
                 && `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"`
                 && ` Target="word/document.xml"/></Relationships>`.
    DATA(lv_doc) = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>`
                && `<w:p><w:r><w:t>{?NOTE}{NOTE}{/NOTE} {DATE:date}</w:t></w:r></w:p>`
                && `<w:p><w:r><w:t>{#T_ITEMS}{MATNR} {NETWR:amount:WAERS}</w:t></w:r></w:p>`
                && `<w:p><w:r><w:t>{!T_SERIALS}none{/T_SERIALS}{#T_SERIALS}{SERNR}{/T_SERIALS}{MATNR}{/T_ITEMS}</w:t></w:r></w:p>`
                && `<w:p><w:r><w:t>{MATNR} {/X}</w:t></w:r></w:p>`
                && `</w:body></w:document>`.
    DATA(lv_docx) = zabapdoc_cl_adoc_docx_context=>zip_pack( VALUE #(
        ( name = `[Content_Types].xml` content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_ct ) )
        ( name = `_rels/.rels`         content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_rels ) )
        ( name = `word/document.xml`   content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( lv_doc ) ) ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_t_placeholder(
                  ( name = `NOTE`      kind = `condition` )
                  ( name = `NOTE`      kind = `value` )
                  ( name = `DATE`      kind = `value` format = `date` )
                  ( name = `T_ITEMS`   kind = `repeat` )
                  ( name = `MATNR`     kind = `value` table = `T_ITEMS` )
                  ( name = `NETWR`     kind = `value` table = `T_ITEMS` format = `amount:WAERS` )
                  ( name = `T_SERIALS` kind = `condition` table = `T_ITEMS` )
                  ( name = `T_SERIALS` kind = `repeat` table = `T_ITEMS` )
                  ( name = `SERNR`     kind = `value` table = `T_SERIALS` )
                  ( name = `MATNR`     kind = `value` ) )
        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->placeholders( ) ).

  ENDMETHOD.

  METHOD none.

    cl_abap_unit_assert=>assert_initial( zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `read` ) )->placeholders( ) ).

  ENDMETHOD.

ENDCLASS.


CLASS ltcl_properties DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    "! The properties the tests set
    CLASS-METHODS sample
      RETURNING
        VALUE(result) TYPE zabapdoc_cl_adoc_docx_reader=>ty_s_properties.

  PRIVATE SECTION.

    METHODS read FOR TESTING.
    METHODS none FOR TESTING.
    METHODS set_new_part FOR TESTING.
    METHODS set_replaces FOR TESTING.
    METHODS set_keeps_others FOR TESTING.
    METHODS set_escapes FOR TESTING.
    METHODS set_twice FOR TESTING.
    METHODS set_root_not_closed FOR TESTING.
    METHODS fraction_of_a_second FOR TESTING.

    "! The package of placeholder.docx with the XML given as its core properties
    CLASS-METHODS with_core
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

ENDCLASS.


CLASS ltcl_properties IMPLEMENTATION.

  METHOD sample.

    result = VALUE #( title   = `Order confirmation`
                      author  = `ACME GmbH`
                      created = `20270104090000`
                      changed = `20270105173015` ).

  ENDMETHOD.

  METHOD read.

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_s_properties( title   = `Delivery note`
                                                                   author  = `Example AG`
                                                                   created = `20261102081500`
                                                                   changed = `20261201163045` )
        act = zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `read` ) )->properties( ) ).

  ENDMETHOD.

  METHOD none.

    cl_abap_unit_assert=>assert_initial( zabapdoc_cl_adoc_docx_reader=>load( ltcl_files=>docx( `placeholder` ) )->properties( ) ).

  ENDMETHOD.

  METHOD set_new_part.

    " a document without core properties: the part, its type and its relationship are made
    DATA(lv_docx) = zabapdoc_cl_adoc_docx=>set_properties( docx       = ltcl_files=>docx( `placeholder` )
                                                           properties = sample( ) ).

    cl_abap_unit_assert=>assert_equals( exp = sample( )
                                        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->properties( ) ).
    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( lv_docx ).
    DATA(lt_part) = lo_pkg->parts( ).
    cl_abap_unit_assert=>assert_equals( exp = zabapdoc_cl_adoc_docx_reader=>cs_core-content_type
                                        act = lt_part[ name = `docProps/core.xml` ]-content_type ).
    cl_abap_unit_assert=>assert_equals( exp = `docProps/core.xml`
                                        act = zabapdoc_cl_adoc_docx_reader=>core_part( lo_pkg ) ).
    cl_abap_unit_assert=>assert_char_cp(
        act = lo_pkg->get_text( `docProps/core.xml` )
        exp = `*<dc:title xmlns:dc="http://purl.org/dc/elements/1.1/">Order confirmation</dc:title>*`
           && `<dcterms:created *xsi:type="dcterms:W3CDTF">2027-01-04T09:00:00Z</dcterms:created>*` ).

  ENDMETHOD.

  METHOD set_replaces.

    DATA(lv_docx) = zabapdoc_cl_adoc_docx=>set_properties( docx       = ltcl_files=>docx( `read` )
                                                           properties = sample( ) ).

    cl_abap_unit_assert=>assert_equals( exp = sample( )
                                        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->properties( ) ).
    " the elements of the part are changed in place
    cl_abap_unit_assert=>assert_char_cp(
        act = zabapdoc_cl_adoc_docx_pkg=>load( lv_docx )->get_text( `docProps/core.xml` )
        exp = `*<dc:title>Order confirmation</dc:title><dc:creator>ACME GmbH</dc:creator>`
           && `<dcterms:created xsi:type="dcterms:W3CDTF">2027-01-04T09:00:00Z</dcterms:created>*` ).

  ENDMETHOD.

  METHOD set_keeps_others.

    " only the title: the rest stays as it was
    DATA(lv_docx) = zabapdoc_cl_adoc_docx=>set_properties( docx       = ltcl_files=>docx( `read` )
                                                           properties = VALUE #( title = `New title` ) ).

    cl_abap_unit_assert=>assert_equals(
        exp = VALUE zabapdoc_cl_adoc_docx_reader=>ty_s_properties( title   = `New title`
                                                                   author  = `Example AG`
                                                                   created = `20261102081500`
                                                                   changed = `20261201163045` )
        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->properties( ) ).

  ENDMETHOD.

  METHOD set_escapes.

    DATA(lv_docx) = zabapdoc_cl_adoc_docx=>set_properties( docx       = ltcl_files=>docx( `read` )
                                                           properties = VALUE #( author = `Smith & Sons <Ltd>` ) ).

    cl_abap_unit_assert=>assert_equals( exp = `Smith & Sons <Ltd>`
                                        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->properties( )-author ).

  ENDMETHOD.

  METHOD with_core.

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( ltcl_files=>docx( `placeholder` ) ).
    lo_pkg->add( name         = `docProps/core.xml`
                 content      = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( xml )
                 content_type = zabapdoc_cl_adoc_docx_reader=>cs_core-content_type ).
    lo_pkg->add_rel( part   = ``
                     type   = zabapdoc_cl_adoc_docx_reader=>cs_core-relationship
                     target = `docProps/core.xml` ).
    result = lo_pkg->render( ).

  ENDMETHOD.

  METHOD set_twice.

    " a root that does not declare the namespace of the title: the element put in
    " declares it, and the second call finds that one instead of adding another
    DATA(lv_docx) = with_core( |<cp:coreProperties xmlns:cp="{ zabapdoc_cl_adoc_docx_reader=>cs_core-namespace }"/>| ).
    lv_docx = zabapdoc_cl_adoc_docx=>set_properties( docx       = lv_docx
                                                     properties = VALUE #( title = `First` ) ).
    lv_docx = zabapdoc_cl_adoc_docx=>set_properties( docx       = lv_docx
                                                     properties = VALUE #( title = `Second` ) ).

    DATA(lv_xml) = zabapdoc_cl_adoc_docx_pkg=>load( lv_docx )->get_text( `docProps/core.xml` ).
    cl_abap_unit_assert=>assert_equals( exp = 1
                                        act = count( val = lv_xml
                                                     sub = `</dc:title>` ) ).
    cl_abap_unit_assert=>assert_equals( exp = `Second`
                                        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->properties( )-title ).

  ENDMETHOD.

  METHOD set_root_not_closed.

    TRY.
        zabapdoc_cl_adoc_docx=>set_properties( docx       = with_core( `<cp:coreProperties>` )
                                               properties = VALUE #( title = `First` ) ).
        cl_abap_unit_assert=>fail( `no exception for core properties that are cut off` ).
      CATCH zabapdoc_cx_adoc_docx_error INTO DATA(lx).
        cl_abap_unit_assert=>assert_char_cp( act = lx->get_text( )
                                             exp = `*not closed*` ).
    ENDTRY.

  ENDMETHOD.

  METHOD fraction_of_a_second.

    " 59.9 seconds are the second 59, not a second 60
    DATA(lv_docx) = with_core( |<cp:coreProperties xmlns:cp="{ zabapdoc_cl_adoc_docx_reader=>cs_core-namespace }"|
                            && | xmlns:dcterms="{ zabapdoc_cl_adoc_docx_reader=>cs_core-dcterms }">|
                            && `<dcterms:created>2027-01-04T09:00:59.9Z</dcterms:created></cp:coreProperties>` ).

    cl_abap_unit_assert=>assert_equals( exp = CONV timestamp( `20270104090059` )
                                        act = zabapdoc_cl_adoc_docx=>read( lv_docx )->properties( )-created ).

  ENDMETHOD.

ENDCLASS.


"! The documents the tests of this class write, for the reference tools of
"! the workflow docx_validate (.github/scripts/docx-validate.mjs)
CLASS ltcl_output DEFINITION FINAL
  FOR TESTING RISK LEVEL HARMLESS DURATION SHORT.

  PUBLIC SECTION.

    TYPES:
      BEGIN OF ty_s_document,
        name       TYPE string,
        docx       TYPE xstring,
        text       TYPE string_table,
        original   TYPE xstring,
        "! title and author the tools must read: title=..., author=...
        properties TYPE string_table,
      END OF ty_s_document,
      ty_t_document TYPE STANDARD TABLE OF ty_s_document WITH EMPTY KEY.

    CLASS-METHODS documents
      RETURNING
        VALUE(result) TYPE ty_t_document.

  PRIVATE SECTION.

    METHODS every_document_reads FOR TESTING.

ENDCLASS.


CLASS ltcl_output IMPLEMENTATION.

  METHOD documents.

    DATA(ls_sample) = ltcl_properties=>sample( ).
    INSERT VALUE #( name       = `reader-properties-new`
                    docx       = zabapdoc_cl_adoc_docx=>set_properties( docx       = ltcl_files=>docx( `placeholder` )
                                                                        properties = ls_sample )
                    text       = VALUE #( ( `Dear {NAME},` ) ( `Thank you for your order.` ) )
                    properties = VALUE #( ( |title={ ls_sample-title }| ) ( |author={ ls_sample-author }| ) ) ) INTO TABLE result.
    INSERT VALUE #( name       = `reader-properties-set`
                    docx       = zabapdoc_cl_adoc_docx=>set_properties( docx       = ltcl_files=>docx( `read` )
                                                                        properties = VALUE #( author = `Smith & Sons <Ltd>` ) )
                    original   = ltcl_files=>docx( `read` )
                    properties = VALUE #( ( `title=Delivery note` ) ( `author=Smith & Sons <Ltd>` ) ) ) INTO TABLE result.

  ENDMETHOD.

  METHOD every_document_reads.

    LOOP AT documents( ) INTO DATA(ls_document).
      cl_abap_unit_assert=>assert_not_initial( act = zabapdoc_cl_adoc_docx=>read( ls_document-docx )->properties( )-title
                                               msg = ls_document-name ).
    ENDLOOP.

  ENDMETHOD.

ENDCLASS.
