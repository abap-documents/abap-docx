"! <p class="shorttext synchronized">docx - fill, create and read Word documents</p>
"! The facade of the DOCX classes: fill( ) fills a template and
"! fill_with_log( ) tells besides what was not replaced, read( ) tells
"! what is in a document, set_properties( ) sets its core properties,
"! create( ) starts a new document without a template.
CLASS zabapdoc_cl_adoc_docx DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.

    "! The name of the package, for a caller that asks what is installed
    CONSTANTS product TYPE string VALUE `abap-docx`.

    "! Fills a template: every placeholder {NAME} gets the value of the
    "! component NAME of the data - see zabapdoc_cl_adoc_docx_tpl.
    "! @parameter template | the document with the placeholders
    "! @parameter data     | a structure, or an object whose public attributes are the values
    "! @parameter result   | the filled document
    "! @raising zabapdoc_cx_adoc_docx_error | the template is no document of WordprocessingML
    CLASS-METHODS fill
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE xstring.

    "! Fills a template and refuses unresolved placeholders in the rendered content.
    "! @raising zabapdoc_cx_adoc_docx_error | invalid package or unresolved fields
    CLASS-METHODS fill_strict
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE xstring.

    "! Fills a template and tells what was not replaced.
    "! @parameter template | the document with the placeholders
    "! @parameter data     | a structure, or an object whose public attributes are the values
    "! @parameter result   | document( ) is the filled document, missing( ) the placeholders that stay
    "! @raising zabapdoc_cx_adoc_docx_error | the template is no document of WordprocessingML
    CLASS-METHODS fill_with_log
      IMPORTING
        !template     TYPE xstring
        !data         TYPE any
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_tpl.

    "! A new document without a template - see zabapdoc_cl_adoc_docx_doc.
    "! @parameter result | the document: add its content, then render( )
    CLASS-METHODS create
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Opens a document for reading - see zabapdoc_cl_adoc_docx_reader.
    "! @parameter val    | the DOCX
    "! @parameter result | the reader: paragraphs( ), text( ), tables( ), placeholders( ), properties( )
    "! @raising zabapdoc_cx_adoc_docx_error | the bytes are no package, or it has no main document
    CLASS-METHODS read
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_reader.

    "! Sets the core properties of a document: title, author, created and
    "! changed - those that are not initial. The part of the core properties
    "! (docProps/core.xml) is made when the document has none.
    "! @parameter docx       | the DOCX
    "! @parameter properties | the properties to set
    "! @parameter result     | the DOCX with the properties
    "! @raising zabapdoc_cx_adoc_docx_error | the bytes are no package
    CLASS-METHODS set_properties
      IMPORTING
        !docx         TYPE xstring
        !properties   TYPE zabapdoc_cl_adoc_docx_reader=>ty_s_properties
      RETURNING
        VALUE(result) TYPE xstring.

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
        VALUE(result) TYPE string.

ENDCLASS.


CLASS zabapdoc_cl_adoc_docx IMPLEMENTATION.

  METHOD set_properties.

    CONSTANTS lc_core TYPE string VALUE `docProps/core.xml`.

    DATA(lo_pkg) = zabapdoc_cl_adoc_docx_pkg=>load( docx ).
    DATA(lv_part) = zabapdoc_cl_adoc_docx_reader=>core_part( lo_pkg ).
    IF lv_part IS INITIAL.
      lv_part = lc_core.
      lo_pkg->add( name         = lv_part
                   content      = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string(
                                      |<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n|
                                   && |<cp:coreProperties xmlns:cp="{ zabapdoc_cl_adoc_docx_reader=>cs_core-namespace }"|
                                   && | xmlns:dc="{ zabapdoc_cl_adoc_docx_reader=>cs_core-dc }"|
                                   && | xmlns:dcterms="{ zabapdoc_cl_adoc_docx_reader=>cs_core-dcterms }"|
                                   && | xmlns:xsi="{ zabapdoc_cl_adoc_docx_reader=>cs_core-xsi }"></cp:coreProperties>| )
                   content_type = zabapdoc_cl_adoc_docx_reader=>cs_core-content_type ).
      lo_pkg->add_rel( part   = ``
                       type   = zabapdoc_cl_adoc_docx_reader=>cs_core-relationship
                       target = lv_part ).
    ENDIF.

    DATA(lv_xml) = lo_pkg->get_text( lv_part ).
    IF properties-title IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `title`
                             namespace = zabapdoc_cl_adoc_docx_reader=>cs_core-dc
                             prefix    = `dc`
                             text      = properties-title ).
    ENDIF.
    IF properties-author IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `creator`
                             namespace = zabapdoc_cl_adoc_docx_reader=>cs_core-dc
                             prefix    = `dc`
                             text      = properties-author ).
    ENDIF.
    IF properties-created IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `created`
                             namespace = zabapdoc_cl_adoc_docx_reader=>cs_core-dcterms
                             prefix    = `dcterms`
                             text      = zabapdoc_cl_adoc_docx_context=>time_get_iso_by_stamp( properties-created )
                             date      = abap_true ).
    ENDIF.
    IF properties-changed IS NOT INITIAL.
      lv_xml = set_property( xml       = lv_xml
                             local     = `modified`
                             namespace = zabapdoc_cl_adoc_docx_reader=>cs_core-dcterms
                             prefix    = `dcterms`
                             text      = zabapdoc_cl_adoc_docx_context=>time_get_iso_by_stamp( properties-changed )
                             date      = abap_true ).
    ENDIF.
    lo_pkg->set_text( name = lv_part
                      text = lv_xml ).
    result = lo_pkg->render( ).

  ENDMETHOD.

  METHOD set_property.

    DATA(lv_text) = zabapdoc_cl_adoc_docx_context=>c_escape_xml( text ).
    DATA(lt_node) = zabapdoc_cl_adoc_docx_pkg=>xml_nodes( xml ).

    " the element there is: its text replaced. Found by its local name, as the
    " reader finds it: the prefix may be declared on the element itself, not on
    " the root - as it is on the one put in below
    LOOP AT lt_node INTO DATA(ls_node)
         WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
      IF ls_node-name <> local AND substring_after( val = ls_node-name
                                                    sub = `:` ) <> local.
        CONTINUE.
      ENDIF.
      IF ls_node-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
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
      lv_element = lv_element && | xmlns:xsi="{ zabapdoc_cl_adoc_docx_reader=>cs_core-xsi }" xsi:type="dcterms:W3CDTF"|.
    ENDIF.
    lv_element = |{ lv_element }>{ lv_text }</{ prefix }:{ local }>|.
    DATA(lv_root) = 0.
    LOOP AT lt_node INTO ls_node WHERE kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-open
                                    OR kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
      lv_root = sy-tabix.
      EXIT.
    ENDLOOP.
    IF lv_root = 0.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_PROPERTIES - the core properties have no root element`.
    ENDIF.
    DATA(ls_root) = lt_node[ lv_root ].
    IF ls_root-kind = zabapdoc_cl_adoc_docx_pkg=>cs_kind-empty.
      lv_open = substring( val = xml
                           off = ls_root-offset
                           len = ls_root-length - 2 ).
      result = substring( val = xml
                          len = ls_root-offset )
            && condense( lv_open ) && `>` && lv_element && |</{ ls_root-name }>|
            && substring( val = xml
                          off = ls_root-offset + ls_root-length ).
    ELSEIF ls_root-match = 0.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_PROPERTIES - the root element { ls_root-name } of the core properties is not closed|.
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

    result = zabapdoc_cl_adoc_docx_reader=>load( val ).

  ENDMETHOD.

  METHOD fill.

    result = fill_with_log( template = template
                            data     = data )->document( ).

  ENDMETHOD.

  METHOD fill_strict.

    DATA(lo_filled) = fill_with_log( template = template
                                     data     = data ).
    DATA(lt_missing) = lo_filled->missing( ).
    IF lt_missing IS NOT INITIAL.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_TEMPLATE - unresolved placeholders: { concat_lines_of( table = lt_missing sep = `, ` ) }|.
    ENDIF.
    result = lo_filled->document( ).

  ENDMETHOD.

  METHOD fill_with_log.

    result = zabapdoc_cl_adoc_docx_tpl=>fill( template = template
                                              data     = data ).

  ENDMETHOD.

ENDCLASS.
