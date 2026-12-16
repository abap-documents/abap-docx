"! <p class="shorttext synchronized">docx - fill, create and read Word documents</p>
"! The facade of the DOCX classes: fill( ) fills a template, read( ) tells
"! what is in a document, set_properties( ) sets its core properties,
"! create( ) starts a new document without a template.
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

    "! A new document without a template - see zabaputil_cl_util_docx_doc.
    "! @parameter result | the document: add its content, then render( )
    CLASS-METHODS create
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_doc.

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

    "! Sets the core properties of a document: title, author, created and
    "! changed - those that are not initial. The part of the core properties
    "! (docProps/core.xml) is made when the document has none.
    "! @parameter docx       | the DOCX
    "! @parameter properties | the properties to set
    "! @parameter result     | the DOCX with the properties
    "! @raising zabaputil_cx_util_docx_error | the bytes are no package
    CLASS-METHODS set_properties
      IMPORTING
        !docx         TYPE xstring
        !properties   TYPE zabaputil_cl_util_docx_reader=>ty_s_properties
      RETURNING
        VALUE(result) TYPE xstring
      RAISING
        zabaputil_cx_util_docx_error.

  PRIVATE SECTION.

    "! The XML of the core properties with one property set: its element
    "! gets the text, or is put in before the end of the root
    CLASS-METHODS set_property
      IMPORTING
        !xml          TYPE string
        !local        TYPE string
        !namespace    TYPE string
        !prefix       TYPE string
        !text         TYPE string
        !date         TYPE abap_bool DEFAULT abap_false
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

ENDCLASS.


CLASS zabaputil_cl_util_docx IMPLEMENTATION.

  METHOD set_properties.

    CONSTANTS lc_core TYPE string VALUE `docProps/core.xml`.

    DATA(lo_pkg) = zabaputil_cl_util_docx_pkg=>load( docx ).
    DATA(lv_part) = zabaputil_cl_util_docx_reader=>core_part( lo_pkg ).
    IF lv_part IS INITIAL.
      lv_part = lc_core.
      lo_pkg->add( name         = lv_part
                   content      = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string(
                                      |<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n|
                                   && |<cp:coreProperties xmlns:cp="{ zabaputil_cl_util_docx_reader=>cs_core-namespace }"|
                                   && | xmlns:dc="{ zabaputil_cl_util_docx_reader=>cs_core-dc }"|
                                   && | xmlns:dcterms="{ zabaputil_cl_util_docx_reader=>cs_core-dcterms }"|
                                   && | xmlns:xsi="{ zabaputil_cl_util_docx_reader=>cs_core-xsi }"></cp:coreProperties>| )
                   content_type = zabaputil_cl_util_docx_reader=>cs_core-content_type ).
      lo_pkg->add_rel( part   = ``
                       type   = zabaputil_cl_util_docx_reader=>cs_core-relationship
                       target = lv_part ).
    ENDIF.

    DATA(lv_xml) = lo_pkg->get_text( lv_part ).
    IF properties-title IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `title`
                             namespace = zabaputil_cl_util_docx_reader=>cs_core-dc
                             prefix    = `dc`
                             text      = properties-title ).
    ENDIF.
    IF properties-author IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `creator`
                             namespace = zabaputil_cl_util_docx_reader=>cs_core-dc
                             prefix    = `dc`
                             text      = properties-author ).
    ENDIF.
    IF properties-created IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `created`
                             namespace = zabaputil_cl_util_docx_reader=>cs_core-dcterms
                             prefix    = `dcterms`
                             text      = zabaputil_cl_util_docx_context=>time_get_iso_by_stamp( properties-created )
                             date      = abap_true ).
    ENDIF.
    IF properties-changed IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `modified`
                             namespace = zabaputil_cl_util_docx_reader=>cs_core-dcterms
                             prefix    = `dcterms`
                             text      = zabaputil_cl_util_docx_context=>time_get_iso_by_stamp( properties-changed )
                             date      = abap_true ).
    ENDIF.
    lo_pkg->set_text( name = lv_part
                      text = lv_xml ).
    result = lo_pkg->render( ).

  ENDMETHOD.

  METHOD set_property.

    DATA(lv_text) = zabaputil_cl_util_docx_context=>c_escape_xml( text ).
    DATA(lt_node) = zabaputil_cl_util_docx_pkg=>xml_nodes( xml ).
    DATA(lv_prefix) = zabaputil_cl_util_docx_pkg=>xml_prefix( xml       = xml
                                                              namespace = namespace ).

    " the element there is: its text replaced
    LOOP AT lt_node INTO DATA(ls_node)
         WHERE ( kind = zabaputil_cl_util_docx_pkg=>cs_kind-open OR kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty ).
      IF ls_node-name <> |{ lv_prefix }{ local }| OR ( lv_prefix IS INITIAL AND ls_node-name CA `:` ).
        CONTINUE.
      ENDIF.
      IF ls_node-kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty.
        DATA(lv_open) = substring( val = xml
                                   off = ls_node-offset
                                   len = ls_node-length - 2 ).
        result = substring( val = xml
                            len = ls_node-offset )
              && condense( lv_open ) && `>` && lv_text && |</{ ls_node-name }>|
              && substring( val = xml
                            off = ls_node-offset + ls_node-length ).
      ELSEIF ls_node-match > 0.
        DATA(ls_close) = lt_node[ ls_node-match ].
        result = substring( val = xml
                            len = ls_node-offset + ls_node-length )
              && lv_text
              && substring( val = xml
                            off = ls_close-offset ).
      ELSE.
        CONTINUE.
      ENDIF.
      RETURN.
    ENDLOOP.

    " none: a new one before the end of the root, its namespaces declared on it
    DATA(lv_element) = |<{ prefix }:{ local } xmlns:{ prefix }="{ namespace }"|.
    IF date = abap_true.
      lv_element = lv_element && | xmlns:xsi="{ zabaputil_cl_util_docx_reader=>cs_core-xsi }" xsi:type="dcterms:W3CDTF"|.
    ENDIF.
    lv_element = |{ lv_element }>{ lv_text }</{ prefix }:{ local }>|.
    DATA(lv_root) = 0.
    LOOP AT lt_node INTO ls_node WHERE kind = zabaputil_cl_util_docx_pkg=>cs_kind-open
                                    OR kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty.
      lv_root = sy-tabix.
      EXIT.
    ENDLOOP.
    IF lv_root = 0.
      RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
        EXPORTING
          val = `DOCX_PROPERTIES - the core properties have no root element`.
    ENDIF.
    DATA(ls_root) = lt_node[ lv_root ].
    IF ls_root-kind = zabaputil_cl_util_docx_pkg=>cs_kind-empty.
      lv_open = substring( val = xml
                           off = ls_root-offset
                           len = ls_root-length - 2 ).
      result = substring( val = xml
                          len = ls_root-offset )
            && condense( lv_open ) && `>` && lv_element && |</{ ls_root-name }>|
            && substring( val = xml
                          off = ls_root-offset + ls_root-length ).
    ELSE.
      ls_close = lt_node[ ls_root-match ].
      result = substring( val = xml
                          len = ls_close-offset )
            && lv_element
            && substring( val = xml
                          off = ls_close-offset ).
    ENDIF.

  ENDMETHOD.

  METHOD create.

    result = NEW #( ).

  ENDMETHOD.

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
