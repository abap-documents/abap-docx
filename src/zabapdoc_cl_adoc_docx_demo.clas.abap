"! <p class="shorttext synchronized">docx - a sample: a delivery note</p>
"! The library tried without a file: template( ) builds a template with
"! the classes themselves, data( ) gives made-up data for it, document( )
"! fills the one with the other. Save the bytes of either as a .docx and
"! open them in Word or LibreOffice.
"!
"!   DATA(lv_template) = zabapdoc_cl_adoc_docx_demo=>template( ).
"!   DATA(lv_docx) = zabapdoc_cl_adoc_docx_demo=>document( ).
CLASS zabapdoc_cl_adoc_docx_demo DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.

    TYPES:
      "! An item of the delivery
      BEGIN OF ty_s_item,
        posnr TYPE n LENGTH 6,
        matnr TYPE string,
        menge TYPE p LENGTH 8 DECIMALS 3,
        meins TYPE c LENGTH 3,
        netwr TYPE p LENGTH 12 DECIMALS 2,
        waers TYPE c LENGTH 5,
      END OF ty_s_item,
      ty_t_item TYPE STANDARD TABLE OF ty_s_item WITH DEFAULT KEY,
      "! The customer
      BEGIN OF ty_s_customer,
        name   TYPE string,
        street TYPE string,
        city   TYPE string,
      END OF ty_s_customer,
      "! The data of the template
      BEGIN OF ty_s_delivery,
        number   TYPE string,
        date     TYPE d,
        customer TYPE ty_s_customer,
        note     TYPE string,
        t_items  TYPE ty_t_item,
      END OF ty_s_delivery.

    "! The template: a delivery note with placeholders, built with create( ).
    "! @parameter result | the DOCX of the template
    "! @raising zabapdoc_cx_adoc_docx_error | the document cannot be written
    CLASS-METHODS template
      RETURNING
        VALUE(result) TYPE xstring.

    "! Made-up data for the template.
    "! @parameter result | a delivery of ACME GmbH to Example AG, of two items
    CLASS-METHODS data
      RETURNING
        VALUE(result) TYPE ty_s_delivery.

    "! The template filled with the data.
    "! @parameter result | the DOCX of the delivery note
    "! @raising zabapdoc_cx_adoc_docx_error | the document cannot be written
    CLASS-METHODS document
      RETURNING
        VALUE(result) TYPE xstring.

  PROTECTED SECTION.

  PRIVATE SECTION.

    TYPES:
      "! The row of the table of the template: the placeholders of an item
      BEGIN OF ty_s_row,
        item     TYPE string,
        material TYPE string,
        quantity TYPE string,
        amount   TYPE string,
      END OF ty_s_row,
      ty_t_row TYPE STANDARD TABLE OF ty_s_row WITH DEFAULT KEY.

ENDCLASS.


CLASS zabapdoc_cl_adoc_docx_demo IMPLEMENTATION.

  METHOD template.

    DATA lo_doc TYPE REF TO zabapdoc_cl_adoc_docx_doc.
    DATA temp19 TYPE ty_t_row.
    DATA temp20 LIKE LINE OF temp19.
    DATA temp14 TYPE string_table.
    DATA temp1 TYPE zabapdoc_cl_adoc_docx_doc=>ty_t_mm.
    DATA temp5 TYPE string_table.
    lo_doc = zabapdoc_cl_adoc_docx=>create( ).
    lo_doc->header( text      = `ACME GmbH - Main Street 1 - Example Town`
                    alignment = zabapdoc_cl_adoc_docx_doc=>cs_alignment-right ).
    lo_doc->footer( text      = `Delivery note {NUMBER} - page {PAGE} of {PAGES}`
                    alignment = zabapdoc_cl_adoc_docx_doc=>cs_alignment-center ).
    lo_doc->paragraph( |{ `{CUSTOMER-NAME}` }<br>{ `{CUSTOMER-STREET}` }<br>{ `{CUSTOMER-CITY}` }| ).
    lo_doc->paragraph( text      = `Example Town, {DATE:date}`
                       alignment = zabapdoc_cl_adoc_docx_doc=>cs_alignment-right ).
    lo_doc->paragraph( text  = `Delivery note {NUMBER}`
                       style = zabapdoc_cl_adoc_docx_doc=>cs_style-title ).
    lo_doc->paragraph( `Dear customer,` ).
    lo_doc->paragraph( `we deliver the following <b>items</b>:` ).
    " one row of placeholders: the row is repeated for every item
    CLEAR temp19.
    temp20-item = `{#T_ITEMS}{POSNR}`.
    temp20-material = `{MATNR}`.
    temp20-quantity = `{MENGE:quantity:MEINS}`.
    temp20-amount = `{NETWR:amount:WAERS}{/T_ITEMS}`.
    INSERT temp20 INTO TABLE temp19.
    CLEAR temp14.
    INSERT `Item` INTO TABLE temp14.
    INSERT `Material` INTO TABLE temp14.
    INSERT `Quantity` INTO TABLE temp14.
    INSERT `Amount` INTO TABLE temp14.
    CLEAR temp1.
    INSERT `20` INTO TABLE temp1.
    INSERT `60` INTO TABLE temp1.
    INSERT `40` INTO TABLE temp1.
    INSERT `40` INTO TABLE temp1.
    CLEAR temp5.
    INSERT `left` INTO TABLE temp5.
    INSERT `left` INTO TABLE temp5.
    INSERT `right` INTO TABLE temp5.
    INSERT `right` INTO TABLE temp5.
    lo_doc->table( data       = temp19
                   titles     = temp14
                   widths     = temp1
                   alignments = temp5 ).
    lo_doc->paragraph( `{?NOTE}<i>Note: {NOTE}</i>{/NOTE}` ).
    lo_doc->paragraph( `Kind regards` ).
    lo_doc->paragraph( `ACME GmbH` ).
    result = lo_doc->render( ).

  ENDMETHOD.

  METHOD data.
    DATA temp16 TYPE zabapdoc_cl_adoc_docx_demo=>ty_t_item.
    DATA temp17 LIKE LINE OF temp16.

    CLEAR result.
    result-number = `DN-2027-0042`.
    result-date = `20270115`.
    CLEAR result-customer.
    result-customer-name = `Example AG`.
    result-customer-street = `Sample Road 7`.
    result-customer-city = `12345 Sample City`.
    result-note = `Please deliver to the gate on the north side.`.
    CLEAR temp16.
    temp17-posnr = `000010`.
    temp17-matnr = `A-100 Bracket`.
    temp17-menge = `12`.
    temp17-meins = `PC`.
    temp17-netwr = `150.00`.
    temp17-waers = `EUR`.
    INSERT temp17 INTO TABLE temp16.
    temp17-posnr = `000020`.
    temp17-matnr = `B-200 Cable, 5 m`.
    temp17-menge = `2.5`.
    temp17-meins = `KG`.
    temp17-netwr = `1234.50`.
    temp17-waers = `EUR`.
    INSERT temp17 INTO TABLE temp16.
    result-t_items = temp16.

  ENDMETHOD.

  METHOD document.

    result = zabapdoc_cl_adoc_docx=>fill( template = template( )
                                           data     = data( ) ).

  ENDMETHOD.

ENDCLASS.
