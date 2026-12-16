"! <p class="shorttext synchronized">docx - a sample: a delivery note</p>
"! The library tried without a file: template( ) builds a template with
"! the classes themselves, data( ) gives made-up data for it, document( )
"! fills the one with the other. Save the bytes of either as a .docx and
"! open them in Word or LibreOffice.
"!
"!   DATA(lv_template) = zabaputil_cl_util_docx_demo=>template( ).
"!   DATA(lv_docx) = zabaputil_cl_util_docx_demo=>document( ).
CLASS zabaputil_cl_util_docx_demo DEFINITION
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
      ty_t_item TYPE STANDARD TABLE OF ty_s_item WITH EMPTY KEY,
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
    "! @raising zabaputil_cx_util_docx_error | the document cannot be written
    CLASS-METHODS template
      RETURNING
        VALUE(result) TYPE xstring
      RAISING
        zabaputil_cx_util_docx_error.

    "! Made-up data for the template.
    "! @parameter result | a delivery of ACME GmbH to Example AG, of two items
    CLASS-METHODS data
      RETURNING
        VALUE(result) TYPE ty_s_delivery.

    "! The template filled with the data.
    "! @parameter result | the DOCX of the delivery note
    "! @raising zabaputil_cx_util_docx_error | the document cannot be written
    CLASS-METHODS document
      RETURNING
        VALUE(result) TYPE xstring
      RAISING
        zabaputil_cx_util_docx_error.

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
      ty_t_row TYPE STANDARD TABLE OF ty_s_row WITH EMPTY KEY.

ENDCLASS.


CLASS zabaputil_cl_util_docx_demo IMPLEMENTATION.

  METHOD template.

    DATA(lo_doc) = zabaputil_cl_util_docx=>create( ).
    lo_doc->header( text      = `ACME GmbH - Main Street 1 - Example Town`
                    alignment = zabaputil_cl_util_docx_doc=>cs_alignment-right ).
    lo_doc->footer( text      = `Delivery note {NUMBER} - page {PAGE} of {PAGES}`
                    alignment = zabaputil_cl_util_docx_doc=>cs_alignment-center ).
    lo_doc->paragraph( |{ `{CUSTOMER-NAME}` }<br>{ `{CUSTOMER-STREET}` }<br>{ `{CUSTOMER-CITY}` }| ).
    lo_doc->paragraph( text      = `Example Town, {DATE:date}`
                       alignment = zabaputil_cl_util_docx_doc=>cs_alignment-right ).
    lo_doc->paragraph( text  = `Delivery note {NUMBER}`
                       style = zabaputil_cl_util_docx_doc=>cs_style-title ).
    lo_doc->paragraph( `Dear customer,` ).
    lo_doc->paragraph( `we deliver the following <b>items</b>:` ).
    " one row of placeholders: the row is repeated for every item
    lo_doc->table( data       = VALUE ty_t_row( ( item     = `{#T_ITEMS}{POSNR}`
                                                  material = `{MATNR}`
                                                  quantity = `{MENGE:quantity:MEINS}`
                                                  amount   = `{NETWR:amount:WAERS}{/T_ITEMS}` ) )
                   titles     = VALUE #( ( `Item` ) ( `Material` ) ( `Quantity` ) ( `Amount` ) )
                   widths     = VALUE #( ( 20 ) ( 60 ) ( 40 ) ( 40 ) )
                   alignments = VALUE #( ( `left` ) ( `left` ) ( `right` ) ( `right` ) ) ).
    lo_doc->paragraph( `{?NOTE}<i>Note: {NOTE}</i>{/NOTE}` ).
    lo_doc->paragraph( `Kind regards` ).
    lo_doc->paragraph( `ACME GmbH` ).
    result = lo_doc->render( ).

  ENDMETHOD.

  METHOD data.

    result = VALUE #( number   = `DN-2027-0042`
                      date     = `20270115`
                      customer = VALUE #( name   = `Example AG`
                                          street = `Sample Road 7`
                                          city   = `12345 Sample City` )
                      note     = `Please deliver to the gate on the north side.`
                      t_items  = VALUE #( ( posnr = `000010`
                                            matnr = `A-100 Bracket`
                                            menge = `12`
                                            meins = `PC`
                                            netwr = `150.00`
                                            waers = `EUR` )
                                          ( posnr = `000020`
                                            matnr = `B-200 Cable, 5 m`
                                            menge = `2.5`
                                            meins = `KG`
                                            netwr = `1234.50`
                                            waers = `EUR` ) ) ).

  ENDMETHOD.

  METHOD document.

    result = zabaputil_cl_util_docx=>fill( template = template( )
                                           data     = data( ) ).

  ENDMETHOD.

ENDCLASS.
