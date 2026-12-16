"! <p class="shorttext synchronized">docx - fill, create and read Word documents</p>
"! The facade of the DOCX classes: fill( ) fills a template; create( ) and
"! read( ) follow.
CLASS zabaputil_cl_util_docx DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.

    "! The name of the package, for a caller that asks what is installed
    CONSTANTS product TYPE string VALUE `abap-docx`.

    "! Fills a template: every placeholder {NAME} gets the value of the
    "! component NAME of the data - see zabaputil_cl_util_docx_tpl.
    "! @parameter template | the document with the placeholders
    "! @parameter data     | a structure, or an object whose public attributes are the values
    "! @parameter result   | the filled document
    "! @raising zabaputil_cx_util_docx_error | the template is no document of WordprocessingML
    CLASS-METHODS fill
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE xstring
      RAISING
        zabaputil_cx_util_docx_error.

ENDCLASS.


CLASS zabaputil_cl_util_docx IMPLEMENTATION.

  METHOD fill.

    result = zabaputil_cl_util_docx_tpl=>fill( template = template
                                                data     = data )->document( ).

  ENDMETHOD.

ENDCLASS.
