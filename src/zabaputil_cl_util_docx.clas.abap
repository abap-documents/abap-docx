"! <p class="shorttext synchronized">docx - fill, create and read Word documents</p>
"! The facade of the DOCX classes: fill( ) fills a template, read( ) tells
"! what is in a document; create( ) follows.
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

    "! Fills a template and tells what was not replaced.
    "! @parameter template | the document with the placeholders
    "! @parameter data     | a structure, or an object whose public attributes are the values
    "! @parameter result   | document( ) is the filled document, missing( ) the placeholders that stay
    "! @raising zabaputil_cx_util_docx_error | the template is no document of WordprocessingML
    CLASS-METHODS fill_with_log
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_tpl
      RAISING
        zabaputil_cx_util_docx_error.

    "! Opens a document for reading - see zabaputil_cl_util_docx_reader.
    "! @parameter val    | the DOCX
    "! @parameter result | the reader: paragraphs( ), text( )
    "! @raising zabaputil_cx_util_docx_error | the bytes are no package, or it has no main document
    CLASS-METHODS read
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_reader
      RAISING
        zabaputil_cx_util_docx_error.

ENDCLASS.


CLASS zabaputil_cl_util_docx IMPLEMENTATION.

  METHOD read.

    result = zabaputil_cl_util_docx_reader=>load( val ).

  ENDMETHOD.

  METHOD fill.

    result = fill_with_log( template = template
                            data     = data )->document( ).

  ENDMETHOD.

  METHOD fill_with_log.

    result = zabaputil_cl_util_docx_tpl=>fill( template = template
                                                data     = data ).

  ENDMETHOD.

ENDCLASS.
