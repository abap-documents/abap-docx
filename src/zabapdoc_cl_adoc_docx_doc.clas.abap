"! <p class="shorttext synchronized">docx - create a document</p>
"! A new document, built without a template: render( ) returns it as DOCX.
"!
"! The document has the page size A4 with margins of 2.5 cm, and the styles
"! Normal, Title, heading 1 to heading 3, List Paragraph and the table style
"! Table Grid - all defined in the document itself, with the font Arial,
"! for which every system that shows a document has a substitute. No font
"! is embedded.
"!
"! The styles are known by their ids (cs_style); a document made here can
"! be the template of fill( ): its text may hold placeholders.
"!
"! A text may carry the markup the forms of abap-pdf write: &lt;b&gt;, &lt;i&gt; and
"! &lt;u&gt; with their ends for bold, italic and underlined, nested as needed,
"! and &lt;br&gt; or &lt;br/&gt; for a line break - so does a line feed. Any other &lt;
"! is text.
"!
"! table( ) writes an internal table of flat rows, one column per component,
"! its values in the user's format by their type - a date, a time and a
"! number as fill( ) shows them with the formats date, time and number. A
"! number is aligned right, any other value left. Widths are millimetres.
"!
"! list( ) writes a bulleted or a numbered list; every numbered list starts
"! at 1. The definitions of the lists go into the numbering part, which
"! the document has only when it has a list.
"!
"! image( ) puts a PNG or a JPEG into a paragraph of its own, in the size
"! given in millimetres; without a size the image has its size in pixels
"! at 96 dpi - made smaller when the page has no room for it -, with one of
"! the two the other keeps the proportion.
"!
"! header( ) and footer( ) set the text of every page's header and footer;
"! {PAGE} in it is the field of the page number, {PAGES} that of the number
"! of pages (ECMA-376 Part 1, 17.16.5.44 and 17.16.5.42) - fields Word and
"! LibreOffice show with the numbers of the page they are on.
"!
"! The methods that add content return the document, so that
"! calls can follow each other: lo_doc->heading( `A` )->paragraph( `B` ).
CLASS zabapdoc_cl_adoc_docx_doc DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    TYPES: BEGIN OF ty_section_data,
             title      TYPE string,
             paragraphs TYPE string_table,
             rows       TYPE string_table,
           END OF ty_section_data,
           ty_sections TYPE STANDARD TABLE OF ty_section_data WITH EMPTY KEY.
    "! Append repeatable sections. Each nonempty item list is a table inside a single outer cell.
    METHODS sections IMPORTING blocks TYPE ty_sections RETURNING VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.


    CONSTANTS:
      "! The ids of the styles the document defines
      BEGIN OF cs_style,
        normal    TYPE string VALUE `Normal`,
        title     TYPE string VALUE `Title`,
        heading1  TYPE string VALUE `Heading1`,
        heading2  TYPE string VALUE `Heading2`,
        heading3  TYPE string VALUE `Heading3`,
        list      TYPE string VALUE `ListParagraph`,
        table     TYPE string VALUE `TableGrid`,
      END OF cs_style.

    CONSTANTS:
      "! The content types and relationship types of the parts (ECMA-376 Part 1, 11.3; Part 4, 9.2)
      BEGIN OF cs_part,
        ct_main      TYPE string VALUE `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml`,
        ct_styles    TYPE string VALUE `application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml`,
        rel_styles   TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`,
        rel_image     TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`,
        ct_header     TYPE string VALUE `application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml`,
        ct_footer     TYPE string VALUE `application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml`,
        ct_numbering  TYPE string VALUE `application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml`,
        rel_numbering TYPE string VALUE `http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering`,
      END OF cs_part.

    CONSTANTS:
      "! The alignments of a paragraph
      BEGIN OF cs_alignment,
        left    TYPE string VALUE `left`,
        center  TYPE string VALUE `center`,
        right   TYPE string VALUE `right`,
        justify TYPE string VALUE `justify`,
      END OF cs_alignment.

    "! Adds a paragraph.
    "! @parameter text      | the text, with the markup &lt;b&gt; &lt;i&gt; &lt;u&gt; &lt;br&gt;
    "! @parameter alignment | left (initial), center, right or justify - see cs_alignment
    "! @parameter style     | the id of a paragraph style - see cs_style; initial for Normal
    "! @parameter result    | the document
    "! @raising zabapdoc_cx_adoc_docx_error | the alignment is none of cs_alignment
    METHODS paragraph
      IMPORTING
        !text         TYPE clike
        !alignment    TYPE clike OPTIONAL
        !style        TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Adds a heading.
    "! @parameter text   | the text, with the markup of paragraph( )
    "! @parameter level  | 1 to 3; less is 1, more is 3
    "! @parameter result | the document
    METHODS heading
      IMPORTING
        !text         TYPE clike
        !level        TYPE i DEFAULT 1
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Adds a page break: what follows starts on a new page.
    "! @parameter result | the document
    METHODS page_break
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! A length in millimetres
    TYPES ty_mm TYPE p LENGTH 8 DECIMALS 1.
    "! The widths of the columns of a table, in millimetres
    TYPES ty_t_mm TYPE STANDARD TABLE OF ty_mm WITH EMPTY KEY.

    "! Adds a table: one column per component of the rows, one row per row.
    "! A table without rows and without titles adds nothing.
    "! @parameter data       | an internal table of flat rows (or of scalars: one column)
    "! @parameter titles     | the titles of the columns: a header row, repeated on every page
    "! @parameter widths     | the widths of the columns in millimetres; initial: the 160 mm between the margins, shared
    "! @parameter alignments | left, center or right per column; initial: right for a number, left for any other
    "! @parameter result     | the document
    "! @raising zabapdoc_cx_adoc_docx_error | an alignment is none of left, center, right
    METHODS table
      IMPORTING
        !data         TYPE ANY TABLE
        !titles       TYPE string_table OPTIONAL
        !widths       TYPE ty_t_mm OPTIONAL
        !alignments   TYPE string_table OPTIONAL
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Adds a list: a paragraph per text, with a bullet or a number.
    "! @parameter t_text   | the texts of the items, with the markup of paragraph( )
    "! @parameter numbered | abap_true for 1. 2. 3. - starting at 1; abap_false for bullets
    "! @parameter result   | the document
    METHODS list
      IMPORTING
        !t_text       TYPE string_table
        !numbered     TYPE abap_bool DEFAULT abap_false
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Adds an image in a paragraph of its own.
    "! @parameter content | the bytes of a PNG or a JPEG
    "! @parameter width   | the width in millimetres; 0: by the height, or by the pixels at 96 dpi
    "! @parameter height  | the height in millimetres; 0: by the width, or by the pixels at 96 dpi
    "! @parameter result  | the document
    "! @raising zabapdoc_cx_adoc_docx_error | the bytes are no PNG and no JPEG, or their size cannot be read
    METHODS image
      IMPORTING
        !content      TYPE xstring
        !width        TYPE ty_mm OPTIONAL
        !height       TYPE ty_mm OPTIONAL
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Sets the header of every page.
    "! @parameter text      | the text, with the markup of paragraph( ); {PAGE} and {PAGES} are fields
    "! @parameter alignment | left (initial), center, right or justify
    "! @parameter result    | the document
    "! @raising zabapdoc_cx_adoc_docx_error | the alignment is none of cs_alignment
    METHODS header
      IMPORTING
        !text         TYPE clike
        !alignment    TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! Sets the footer of every page.
    "! @parameter text      | the text, with the markup of paragraph( ); {PAGE} and {PAGES} are fields
    "! @parameter alignment | left (initial), center, right or justify
    "! @parameter result    | the document
    "! @raising zabapdoc_cx_adoc_docx_error | the alignment is none of cs_alignment
    METHODS footer
      IMPORTING
        !text         TYPE clike
        !alignment    TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_doc.

    "! The document as DOCX.
    "! @parameter result | the bytes of the package
    "! @raising zabapdoc_cx_adoc_docx_error | the ZIP cannot be written
    METHODS render
      RETURNING
        VALUE(result) TYPE xstring.

  PROTECTED SECTION.

  PRIVATE SECTION.
    "! Adds an empty paragraph when the body ends with a table: Word shows
    "! two tables without one between them as a single table.
    METHODS separate_table.


    "! the content of the body, as it is added
    DATA mv_body TYPE string.
    TYPES:
      BEGIN OF ty_s_image,
        content   TYPE xstring,
        extension TYPE string,
      END OF ty_s_image.
    "! the images, in their order: the index is in the name of the part and the id
    DATA mt_image TYPE STANDARD TABLE OF ty_s_image WITH EMPTY KEY.

    "! The type and the size in pixels of a PNG or a JPEG; empty type for other bytes
    CLASS-METHODS image_info
      IMPORTING
        !content TYPE xstring
      EXPORTING
        !type    TYPE string
        !width   TYPE i
        !height  TYPE i.

    "! An unsigned number of bytes, the most significant first; 0 when it does not fit an i
    CLASS-METHODS number
      IMPORTING
        !content      TYPE xstring
        !offset       TYPE i
        !length       TYPE i
      RETURNING
        VALUE(result) TYPE i.

    "! the paragraphs of the header and of the footer; empty when there is none
    DATA mv_header TYPE string.
    DATA mv_footer TYPE string.

    "! The paragraph of a header or a footer: the runs of its text, the fields in it
    CLASS-METHODS header_footer
      IMPORTING
        !text         TYPE string
        !alignment    TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! The value of w:jc for an alignment of cs_alignment; empty for left
    CLASS-METHODS jc
      IMPORTING
        !alignment    TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! the lists, in their order: numbered or not; the index is the numId
    DATA mt_list TYPE STANDARD TABLE OF abap_bool WITH EMPTY KEY.

    "! The part of the numbering: a bullet and a number definition, a w:num per list
    METHODS numbering
      RETURNING
        VALUE(result) TYPE string.

    "! A paragraph of WordprocessingML: its properties, then its runs
    CLASS-METHODS p
      IMPORTING
        !runs         TYPE string
        !style        TYPE string OPTIONAL
        !alignment    TYPE string OPTIONAL
      RETURNING
        VALUE(result) TYPE string.

    "! The runs of a text with markup; with fields {PAGE} and {PAGES} are fields
    CLASS-METHODS runs
      IMPORTING
        !text         TYPE string
        !fields       TYPE abap_bool DEFAULT abap_false
      RETURNING
        VALUE(result) TYPE string.

    "! The runs of a text without markup: a line feed is a line break
    CLASS-METHODS plain_runs
      IMPORTING
        !text         TYPE string
        !bold         TYPE i DEFAULT 0
      RETURNING
        VALUE(result) TYPE string.

    "! A run of text with its formatting
    CLASS-METHODS run
      IMPORTING
        !text         TYPE string
        !bold         TYPE i
        !italic       TYPE i
        !underline    TYPE i
        !fields       TYPE abap_bool DEFAULT abap_false
      RETURNING
        VALUE(result) TYPE string.

    "! A run of a text with its run properties (w:rPr, or empty)
    CLASS-METHODS text_run
      IMPORTING
        !text         TYPE string
        !properties   TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The runs of a text with the fields {PAGE} and {PAGES}, all with the same run properties
    CLASS-METHODS field_runs
      IMPORTING
        !text         TYPE string
        !properties   TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The text with a line feed for every line break: CR LF and CR alone too
    CLASS-METHODS line_feeds
      IMPORTING
        !text         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A value as text in the user's format, by its type
    CLASS-METHODS cell_text
      IMPORTING
        !val          TYPE any
      RETURNING
        VALUE(result) TYPE string.

    "! True for a type kind of a number
    CLASS-METHODS is_number
      IMPORTING
        !kind         TYPE string
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! A cell of a table: its width in twips, its alignment, its runs
    CLASS-METHODS cell
      IMPORTING
        !width        TYPE i
        !alignment    TYPE string
        !runs         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! Millimetres in twentieths of a point
    CLASS-METHODS twips
      IMPORTING
        !mm           TYPE ty_mm
      RETURNING
        VALUE(result) TYPE i.

    "! The part of the styles
    CLASS-METHODS styles
      RETURNING
        VALUE(result) TYPE string.

    "! The section properties: the page and its margins
    METHODS section
      RETURNING
        VALUE(result) TYPE string.

    "! The bytes of a text, UTF-8
    CLASS-METHODS utf8
      IMPORTING
        !val          TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

ENDCLASS.


CLASS zabapdoc_cl_adoc_docx_doc IMPLEMENTATION.

  METHOD paragraph.

    mv_body = mv_body && p( runs      = runs( |{ text }| )
                            style     = condense( style )
                            alignment = jc( alignment ) ).
    result = me.

  ENDMETHOD.

  METHOD jc.

    CASE to_lower( condense( alignment ) ).
      WHEN `` OR cs_alignment-left.
        result = ``.
      WHEN cs_alignment-center.
        result = `center`.
      WHEN cs_alignment-right.
        result = `right`.
      WHEN cs_alignment-justify.
        result = `both`.
      WHEN OTHERS.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = |DOCX_CREATE - the alignment { alignment } is none of left, center, right, justify|.
    ENDCASE.

  ENDMETHOD.

  METHOD header.

    mv_header = header_footer( text      = |{ text }|
                               alignment = alignment ).
    result = me.

  ENDMETHOD.

  METHOD footer.

    mv_footer = header_footer( text      = |{ text }|
                               alignment = alignment ).
    result = me.

  ENDMETHOD.

  METHOD header_footer.

    result = p( runs      = runs( text   = text
                                  fields = abap_true )
                alignment = jc( alignment ) ).

  ENDMETHOD.

  METHOD field_runs.

    DATA lv_from TYPE i.

    " the text between the fields as runs, a field as w:fldSimple with its last value
    DATA(lv_at) = 0.
    DO.
      DATA(lv_page) = find( val = text
                            sub = `{PAGE}`
                            off = lv_at ).
      DATA(lv_pages) = find( val = text
                             sub = `{PAGES}`
                             off = lv_at ).
      IF lv_page < 0 AND lv_pages < 0.
        EXIT.
      ENDIF.
      DATA(lv_is_pages) = xsdbool( lv_page < 0 OR ( lv_pages >= 0 AND lv_pages < lv_page ) ).
      DATA(lv_field) = COND i( WHEN lv_is_pages = abap_true THEN lv_pages ELSE lv_page ).
      IF lv_field > lv_from.
        result = result && text_run( text       = substring( val = text
                                                             off = lv_from
                                                             len = lv_field - lv_from )
                                     properties = properties ).
      ENDIF.
      DATA(lv_instruction) = COND string( WHEN lv_is_pages = abap_true THEN `NUMPAGES` ELSE `PAGE` ).
      result = |{ result }<w:fldSimple w:instr=" { lv_instruction } "><w:r>{ properties }<w:t>1</w:t></w:r></w:fldSimple>|.
      lv_from = lv_field + COND i( WHEN lv_is_pages = abap_true THEN 7 ELSE 6 ).
      lv_at = lv_from.
    ENDDO.
    IF lv_from < strlen( text ).
      result = result && text_run( text       = substring( val = text
                                                           off = lv_from )
                                   properties = properties ).
    ENDIF.

  ENDMETHOD.

  METHOD heading.

    DATA(lv_level) = nmax( val1 = 1
                           val2 = nmin( val1 = 3
                                        val2 = level ) ).
    mv_body = mv_body && p( runs  = runs( |{ text }| )
                            style = |Heading{ lv_level }| ).
    result = me.

  ENDMETHOD.

  METHOD page_break.

    mv_body = mv_body && `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`.
    result = me.

  ENDMETHOD.

  METHOD image.

    DATA lv_type   TYPE string.
    DATA lv_pixels_x TYPE i.
    DATA lv_pixels_y TYPE i.
    DATA lv_cx     TYPE p LENGTH 16 DECIMALS 0.
    DATA lv_cy     TYPE p LENGTH 16 DECIMALS 0.

    image_info( EXPORTING content = content
                IMPORTING type    = lv_type
                          width   = lv_pixels_x
                          height  = lv_pixels_y ).
    IF lv_type IS INITIAL OR lv_pixels_x <= 0 OR lv_pixels_y <= 0.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_CREATE - the image is no PNG and no JPEG whose size can be read`.
    ENDIF.

    " English metric units: 36000 a millimetre, 9525 a pixel at 96 dpi
    IF width > 0 AND height > 0.
      lv_cx = width * 36000.
      lv_cy = height * 36000.
    ELSEIF width > 0.
      lv_cx = width * 36000.
      lv_cy = lv_cx * lv_pixels_y / lv_pixels_x.
    ELSEIF height > 0.
      lv_cy = height * 36000.
      lv_cx = lv_cy * lv_pixels_x / lv_pixels_y.
    ELSE.
      lv_cx = lv_pixels_x * 9525.
      lv_cy = lv_pixels_y * 9525.
      " no larger than the page between its margins, 160 x 247 mm: what is
      " beyond would be cut off
      IF lv_cx > 160 * 36000.
        lv_cx = 160 * 36000.
        lv_cy = lv_cx * lv_pixels_y / lv_pixels_x.
      ENDIF.
      IF lv_cy > 247 * 36000.
        lv_cy = 247 * 36000.
        lv_cx = lv_cy * lv_pixels_x / lv_pixels_y.
      ENDIF.
    ENDIF.

    INSERT VALUE #( content   = content
                    extension = COND #( WHEN lv_type = `image/png` THEN `png` ELSE `jpeg` ) ) INTO TABLE mt_image.
    DATA(lv_number) = lines( mt_image ).
    DATA(lv_cx_text) = condense( CONV string( lv_cx ) ).
    DATA(lv_cy_text) = condense( CONV string( lv_cy ) ).
    mv_body = mv_body
           && |<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">|
           && |<wp:extent cx="{ lv_cx_text }" cy="{ lv_cy_text }"/>|
           && |<wp:docPr id="{ lv_number }" name="Picture { lv_number }"/>|
           && |<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>|
           && |<pic:nvPicPr><pic:cNvPr id="0" name="image{ lv_number }"/><pic:cNvPicPr/></pic:nvPicPr>|
           && |<pic:blipFill><a:blip r:embed="rIdImage{ lv_number }"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>|
           && |<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{ lv_cx_text }" cy="{ lv_cy_text }"/></a:xfrm>|
           && |<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>|
           && |</wp:inline></w:drawing></w:r></w:p>|.
    result = me.

  ENDMETHOD.

  METHOD image_info.

    CONSTANTS lc_png TYPE x LENGTH 8 VALUE '89504E470D0A1A0A'.
    CONSTANTS lc_jpeg TYPE x LENGTH 3 VALUE 'FFD8FF'.

    CLEAR type.
    CLEAR width.
    CLEAR height.
    DATA(lv_length) = xstrlen( content ).
    IF lv_length >= 24 AND content(8) = lc_png.
      " the header chunk IHDR follows the signature: width and height of 4 bytes
      type = `image/png`.
      width = number( content = content
                      offset  = 16
                      length  = 4 ).
      height = number( content = content
                       offset  = 20
                       length  = 4 ).
    ELSEIF lv_length >= 4 AND content(3) = lc_jpeg.
      " the segments behind the start of image, up to a start of frame:
      " FFC0 to FFCF but C4 (Huffman tables), C8 and CC
      type = `image/jpeg`.
      DATA(lv_at) = 2.
      WHILE lv_at + 9 <= lv_length.
        IF number( content = content
                   offset  = lv_at
                   length  = 1 ) <> 255.
          RETURN.
        ENDIF.
        DATA(lv_marker) = number( content = content
                                  offset  = lv_at + 1
                                  length  = 1 ).
        IF lv_marker = 255.
          " any number of FF may fill the space before a marker
          lv_at = lv_at + 1.
          CONTINUE.
        ENDIF.
        IF lv_marker BETWEEN 192 AND 207 AND lv_marker <> 196 AND lv_marker <> 200 AND lv_marker <> 204.
          height = number( content = content
                           offset  = lv_at + 5
                           length  = 2 ).
          width = number( content = content
                          offset  = lv_at + 7
                          length  = 2 ).
          RETURN.
        ENDIF.
        lv_at = lv_at + 2 + number( content = content
                                    offset  = lv_at + 2
                                    length  = 2 ).
      ENDWHILE.
    ENDIF.

  ENDMETHOD.

  METHOD number.

    DATA lv_byte  TYPE x LENGTH 1.
    DATA lv_value TYPE i.

    DO length TIMES.
      DATA(lv_at) = offset + sy-index - 1.
      IF lv_at >= xstrlen( content ).
        RETURN.
      ENDIF.
      " the first of 4 bytes of a valid image size is never above 127; a
      " number that does not fit an i is no size: 0
      IF result > 8388607.
        result = 0.
        RETURN.
      ENDIF.
      lv_byte = content+lv_at(1).
      lv_value = lv_byte.
      result = result * 256 + lv_value.
    ENDDO.

  ENDMETHOD.

  METHOD list.

    result = me.
    IF t_text IS INITIAL.
      RETURN.
    ENDIF.
    INSERT numbered INTO TABLE mt_list.
    DATA(lv_id) = lines( mt_list ).
    LOOP AT t_text INTO DATA(lv_text).
      mv_body = mv_body && |<w:p><w:pPr><w:pStyle w:val="{ cs_style-list }"/>|
                        && |<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{ lv_id }"/></w:numPr></w:pPr>|
                        && |{ runs( lv_text ) }</w:p>|.
    ENDLOOP.

  ENDMETHOD.

  METHOD numbering.

    " abstract 0: a bullet (U+2022 as a character reference), abstract 1: 1. 2. 3.
    result = |<w:numbering xmlns:w="{ zabapdoc_cl_adoc_docx_tpl=>ns_main }">|
          && `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>`
          && `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#8226;"/>`
          && `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>`
          && `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>`
          && `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>`
          && `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>`.
    LOOP AT mt_list INTO DATA(lv_numbered).
      " every numbered list starts at 1
      DATA(lv_abstract) = COND string( WHEN lv_numbered = abap_true THEN `1` ELSE `0` ).
      result = result && |<w:num w:numId="{ sy-tabix }"><w:abstractNumId w:val="{ lv_abstract }"/>|
                      && COND string( WHEN lv_numbered = abap_true
                                      THEN `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>` )
                      && `</w:num>`.
    ENDLOOP.
    result = result && `</w:numbering>`.

  ENDMETHOD.

  METHOD table.

    CONSTANTS lc_text_width TYPE ty_mm VALUE 160.

    DATA lt_name   TYPE string_table.
    DATA lt_width  TYPE STANDARD TABLE OF i WITH EMPTY KEY.
    DATA lt_align  TYPE string_table.
    DATA lv_column TYPE i.
    DATA lr_row    TYPE REF TO data.
    DATA lv_mm     TYPE ty_mm.

    FIELD-SYMBOLS <value> TYPE any.
    FIELD-SYMBOLS <first> TYPE any.

    result = me.
    IF data IS INITIAL AND titles IS INITIAL.
      RETURN.
    ENDIF.

    " the columns: the components of a row, or the row itself when it has none
    TRY.
        LOOP AT zabapdoc_cl_adoc_docx_context=>rtti_get_t_attri_by_any( data ) INTO DATA(ls_component).
          INSERT ls_component-name INTO TABLE lt_name.
        ENDLOOP.
      CATCH cx_root.
        CLEAR lt_name.
    ENDTRY.
    " a component that is no flat value is no column. Told by a row of the type
    " of the table, not by its first row: a table without rows has the same columns
    CREATE DATA lr_row LIKE LINE OF data.
    ASSIGN lr_row->* TO <first>.
    DATA(lv_row_kind) = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <first> ).
    DATA(lv_components) = lines( lt_name ).
    LOOP AT lt_name INTO DATA(lv_name).
      DATA(lv_index) = sy-tabix.
      ASSIGN COMPONENT lv_name OF STRUCTURE <first> TO <value>.
      DATA(lv_kind) = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <value> ).
      IF lv_kind CA `uvhrl`.
        DELETE lt_name INDEX lv_index.
      ENDIF.
    ENDLOOP.
    " rows that are, or hold nothing but, structures, tables and references
    " have no value to show
    IF ( lv_components = 0 AND lv_row_kind CA `uvhrl` ) OR ( lv_components > 0 AND lt_name IS INITIAL ).
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_CREATE - the rows of the table have no column: no component is a value`.
    ENDIF.
    DATA(lv_columns) = nmax( val1 = 1
                             val2 = lines( lt_name ) ).

    " widths and alignments per column
    DO lv_columns TIMES.
      lv_column = sy-index.
      " an initial width is none, as one that is not given
      CLEAR lv_mm.
      IF lv_column <= lines( widths ).
        lv_mm = widths[ lv_column ].
      ENDIF.
      IF lv_mm <= 0.
        lv_mm = lc_text_width / lv_columns.
      ENDIF.
      INSERT twips( lv_mm ) INTO TABLE lt_width.
      DATA(lv_align) = COND string( WHEN lv_column <= lines( alignments ) THEN to_lower( condense( alignments[ lv_column ] ) ) ).
      IF lv_align IS NOT INITIAL AND lv_align <> cs_alignment-left AND lv_align <> cs_alignment-center
          AND lv_align <> cs_alignment-right.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = |DOCX_CREATE - the alignment { lv_align } is none of left, center, right|.
      ENDIF.
      INSERT lv_align INTO TABLE lt_align.
    ENDDO.

    DATA(lv_grid) = ``.
    DATA(lv_total) = 0.
    LOOP AT lt_width INTO DATA(lv_width).
      lv_grid = |{ lv_grid }<w:gridCol w:w="{ lv_width }"/>|.
      lv_total = lv_total + lv_width.
    ENDLOOP.
    DATA(lv_xml) = |<w:tbl><w:tblPr><w:tblStyle w:val="{ cs_style-table }"/><w:tblW w:w="{ lv_total }" w:type="dxa"/>|
                && |<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>|
                && |</w:tblPr><w:tblGrid>{ lv_grid }</w:tblGrid>|.

    " the header row
    IF titles IS NOT INITIAL.
      lv_xml = lv_xml && `<w:tr><w:trPr><w:tblHeader/></w:trPr>`.
      DO lv_columns TIMES.
        lv_column = sy-index.
        lv_xml = lv_xml && cell( width     = lt_width[ lv_column ]
                                 alignment = lt_align[ lv_column ]
                                 runs      = COND #( WHEN lv_column <= lines( titles )
                                                     THEN plain_runs( text = titles[ lv_column ]
                                                                      bold = 1 ) ) ).
      ENDDO.
      lv_xml = lv_xml && `</w:tr>`.
    ENDIF.

    " a row per row
    LOOP AT data ASSIGNING FIELD-SYMBOL(<row>).
      lv_xml = lv_xml && `<w:tr>`.
      DO lv_columns TIMES.
        lv_column = sy-index.
        IF lt_name IS INITIAL.
          ASSIGN <row> TO <value>.
        ELSE.
          ASSIGN COMPONENT lt_name[ lv_column ] OF STRUCTURE <row> TO <value>.
        ENDIF.
        lv_kind = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( <value> ).
        lv_align = lt_align[ lv_column ].
        IF lv_align IS INITIAL AND is_number( lv_kind ) = abap_true.
          lv_align = cs_alignment-right.
        ENDIF.
        lv_xml = lv_xml && cell( width     = lt_width[ lv_column ]
                                 alignment = lv_align
                                 runs      = plain_runs( cell_text( <value> ) ) ).
      ENDDO.
      lv_xml = lv_xml && `</w:tr>`.
    ENDLOOP.
    separate_table( ).
    mv_body = |{ mv_body }{ lv_xml }</w:tbl>|.

  ENDMETHOD.

  METHOD separate_table.

    IF strlen( mv_body ) >= 8 AND substring( val = mv_body
                                             off = strlen( mv_body ) - 8 ) = `</w:tbl>`.
      mv_body = mv_body && `<w:p/>`.
    ENDIF.

  ENDMETHOD.

  METHOD cell.

    DATA(lv_properties) = COND string( WHEN alignment IS NOT INITIAL AND alignment <> cs_alignment-left
                                       THEN |<w:pPr><w:jc w:val="{ alignment }"/></w:pPr>| ).
    result = |<w:tc><w:tcPr><w:tcW w:w="{ width }" w:type="dxa"/></w:tcPr><w:p>{ lv_properties }{ runs }</w:p></w:tc>|.

  ENDMETHOD.

  METHOD cell_text.

    DATA(lv_kind) = zabapdoc_cl_adoc_docx_context=>rtti_get_type_kind( val ).
    IF lv_kind = `D` OR lv_kind = `T` OR is_number( lv_kind ) = abap_true.
      result = zabapdoc_cl_adoc_docx_context=>conv_get_text_by_user( val ).
    ELSE.
      result = |{ val }|.
    ENDIF.

  ENDMETHOD.

  METHOD is_number.

    result = xsdbool( kind = `I` OR kind = `b` OR kind = `s` OR kind = `8` OR kind = `P`
                      OR kind = `F` OR kind = `a` OR kind = `e` ).

  ENDMETHOD.

  METHOD twips.

    " 1440 twips are an inch of 25.4 mm
    result = round( val = mm * 1440 / `25.4`
                    dec = 0 ).

  ENDMETHOD.

  METHOD p.

    DATA(lv_properties) = ``.
    IF style IS NOT INITIAL AND style <> cs_style-normal.
      lv_properties = |<w:pStyle w:val="{ zabapdoc_cl_adoc_docx_context=>c_escape_xml( style ) }"/>|.
    ENDIF.
    IF alignment IS NOT INITIAL.
      lv_properties = |{ lv_properties }<w:jc w:val="{ alignment }"/>|.
    ENDIF.
    IF lv_properties IS NOT INITIAL.
      lv_properties = |<w:pPr>{ lv_properties }</w:pPr>|.
    ENDIF.
    result = |<w:p>{ lv_properties }{ runs }</w:p>|.

  ENDMETHOD.

  METHOD runs.

    DATA lv_bold      TYPE i.
    DATA lv_italic    TYPE i.
    DATA lv_underline TYPE i.
    DATA lv_from      TYPE i.
    DATA lv_tag       TYPE string.

    DATA(lv_text) = line_feeds( text ).
    DATA(lv_length) = strlen( lv_text ).
    DATA(lv_at) = 0.
    WHILE lv_at < lv_length.
      DATA(lv_next) = find_any_of( val = lv_text
                                   sub = |<\n|
                                   off = lv_at ).
      IF lv_next < 0.
        EXIT.
      ENDIF.
      " a tag of the markup: the text before it is a run
      CLEAR lv_tag.
      IF substring( val = lv_text
                    off = lv_next
                    len = 1 ) = |\n|.
        lv_tag = `br`.
        DATA(lv_tag_end) = lv_next + 1.
      ELSE.
        lv_tag_end = find( val = lv_text
                           sub = `>`
                           off = lv_next ).
        IF lv_tag_end > 0 AND lv_tag_end - lv_next <= 6.
          lv_tag = condense( to_lower( substring( val = lv_text
                                                  off = lv_next + 1
                                                  len = lv_tag_end - lv_next - 1 ) ) ).
          lv_tag = replace( val  = lv_tag
                            sub  = ` `
                            with = ``
                            occ  = 0 ).
          lv_tag_end = lv_tag_end + 1.
        ENDIF.
      ENDIF.
      IF lv_tag <> `b` AND lv_tag <> `/b` AND lv_tag <> `i` AND lv_tag <> `/i` AND lv_tag <> `u` AND lv_tag <> `/u`
          AND lv_tag <> `br` AND lv_tag <> `br/`.
        " no markup: text
        lv_at = lv_next + 1.
        CONTINUE.
      ENDIF.
      IF lv_next > lv_from.
        result = result && run( text      = substring( val = lv_text
                                                       off = lv_from
                                                       len = lv_next - lv_from )
                                bold      = lv_bold
                                italic    = lv_italic
                                underline = lv_underline
                                fields    = fields ).
      ENDIF.
      CASE lv_tag.
        WHEN `b`.
          lv_bold = lv_bold + 1.
        WHEN `/b`.
          lv_bold = nmax( val1 = 0
                          val2 = lv_bold - 1 ).
        WHEN `i`.
          lv_italic = lv_italic + 1.
        WHEN `/i`.
          lv_italic = nmax( val1 = 0
                            val2 = lv_italic - 1 ).
        WHEN `u`.
          lv_underline = lv_underline + 1.
        WHEN `/u`.
          lv_underline = nmax( val1 = 0
                               val2 = lv_underline - 1 ).
        WHEN OTHERS.
          result = result && `<w:r><w:br/></w:r>`.
      ENDCASE.
      lv_from = lv_tag_end.
      lv_at = lv_tag_end.
    ENDWHILE.
    IF lv_from < lv_length.
      result = result && run( text      = substring( val = lv_text
                                                     off = lv_from )
                              bold      = lv_bold
                              italic    = lv_italic
                              underline = lv_underline
                              fields    = fields ).
    ENDIF.

  ENDMETHOD.

  METHOD line_feeds.

    result = replace( val  = text
                      sub  = |\r\n|
                      with = |\n|
                      occ  = 0 ).
    result = replace( val  = result
                      sub  = |\r|
                      with = |\n|
                      occ  = 0 ).

  ENDMETHOD.

  METHOD plain_runs.

    DATA(lv_text) = line_feeds( text ).
    SPLIT lv_text AT |\n| INTO TABLE DATA(lt_line).
    LOOP AT lt_line INTO DATA(lv_line).
      IF sy-tabix > 1.
        result = result && `<w:r><w:br/></w:r>`.
      ENDIF.
      IF lv_line IS NOT INITIAL.
        result = result && run( text      = lv_line
                                bold      = bold
                                italic    = 0
                                underline = 0 ).
      ENDIF.
    ENDLOOP.
    " SPLIT leaves out an empty last line: a break at the end is a break all the same
    IF lv_text IS NOT INITIAL AND substring( val = lv_text
                                             off = strlen( lv_text ) - 1 ) = |\n|.
      result = result && `<w:r><w:br/></w:r>`.
    ENDIF.

  ENDMETHOD.

  METHOD run.

    DATA(lv_properties) = ``.
    IF bold > 0.
      lv_properties = lv_properties && `<w:b/>`.
    ENDIF.
    IF italic > 0.
      lv_properties = lv_properties && `<w:i/>`.
    ENDIF.
    IF underline > 0.
      lv_properties = lv_properties && `<w:u w:val="single"/>`.
    ENDIF.
    IF lv_properties IS NOT INITIAL.
      lv_properties = |<w:rPr>{ lv_properties }</w:rPr>|.
    ENDIF.
    IF fields = abap_true.
      result = field_runs( text       = text
                           properties = lv_properties ).
    ELSE.
      result = text_run( text       = text
                         properties = lv_properties ).
    ENDIF.

  ENDMETHOD.

  METHOD text_run.

    " a tab is an element of its own; as a character it is a white space like others
    DATA(lv_text) = replace( val  = zabapdoc_cl_adoc_docx_context=>c_escape_xml( text )
                             sub  = `&#x9;`
                             with = `</w:t><w:tab/><w:t xml:space="preserve">`
                             occ  = 0 ).
    result = |<w:r>{ properties }<w:t xml:space="preserve">{ lv_text }</w:t></w:r>|.

  ENDMETHOD.

  METHOD render.

    CONSTANTS lc_declaration TYPE string VALUE `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`.

    DATA(lv_types) = lc_declaration
                  && `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && |<Default Extension="rels" ContentType="{ zabapdoc_cl_adoc_docx_pkg=>ct_relationships }"/>|
                  && `<Default Extension="xml" ContentType="application/xml"/>`
                  && |<Override PartName="/word/document.xml" ContentType="{ cs_part-ct_main }"/>|
                  && |<Override PartName="/word/styles.xml" ContentType="{ cs_part-ct_styles }"/>|
                  && COND string( WHEN mt_list IS NOT INITIAL
                                  THEN |<Override PartName="/word/numbering.xml" ContentType="{ cs_part-ct_numbering }"/>| )
                  && COND string( WHEN line_exists( mt_image[ extension = `png` ] )
                                  THEN `<Default Extension="png" ContentType="image/png"/>` )
                  && COND string( WHEN line_exists( mt_image[ extension = `jpeg` ] )
                                  THEN `<Default Extension="jpeg" ContentType="image/jpeg"/>` )
                  && COND string( WHEN mv_header IS NOT INITIAL
                                  THEN |<Override PartName="/word/header1.xml" ContentType="{ cs_part-ct_header }"/>| )
                  && COND string( WHEN mv_footer IS NOT INITIAL
                                  THEN |<Override PartName="/word/footer1.xml" ContentType="{ cs_part-ct_footer }"/>| )
                  && `</Types>`.
    DATA(lv_rels) = lc_declaration
                 && |<Relationships xmlns="{ zabapdoc_cl_adoc_docx_pkg=>ns_relationships }">|
                 && |<Relationship Id="rId1" Type="{ zabapdoc_cl_adoc_docx_tpl=>cs_rel-office_document }" Target="word/document.xml"/>|
                 && `</Relationships>`.
    DATA(lv_document_rels) = lc_declaration
                          && |<Relationships xmlns="{ zabapdoc_cl_adoc_docx_pkg=>ns_relationships }">|
                          && |<Relationship Id="rId1" Type="{ cs_part-rel_styles }" Target="styles.xml"/>|
                          && COND string( WHEN mt_list IS NOT INITIAL
                                          THEN |<Relationship Id="rId2" Type="{ cs_part-rel_numbering }" Target="numbering.xml"/>| ).
    LOOP AT mt_image INTO DATA(ls_image).
      lv_document_rels = lv_document_rels
                      && |<Relationship Id="rIdImage{ sy-tabix }" Type="{ cs_part-rel_image }"|
                      && | Target="media/image{ sy-tabix }.{ ls_image-extension }"/>|.
    ENDLOOP.
    IF mv_header IS NOT INITIAL.
      lv_document_rels = |{ lv_document_rels }<Relationship Id="rIdHeader" Type="{ zabapdoc_cl_adoc_docx_tpl=>cs_rel-header }"|
                      && | Target="header1.xml"/>|.
    ENDIF.
    IF mv_footer IS NOT INITIAL.
      lv_document_rels = |{ lv_document_rels }<Relationship Id="rIdFooter" Type="{ zabapdoc_cl_adoc_docx_tpl=>cs_rel-footer }"|
                      && | Target="footer1.xml"/>|.
    ENDIF.
    lv_document_rels = lv_document_rels && `</Relationships>`.
    " a body holds a paragraph at least, as one Word writes does
    DATA(lv_body) = COND string( WHEN mv_body IS INITIAL THEN `<w:p/>` ELSE mv_body ).
    " a body that ends with a table gets a paragraph behind it, as one Word writes does
    IF strlen( lv_body ) >= 8 AND substring( val = lv_body
                                             off = strlen( lv_body ) - 8 ) = `</w:tbl>`.
      lv_body = lv_body && `<w:p/>`.
    ENDIF.
    DATA(lv_document) = lc_declaration
                     && |<w:document xmlns:w="{ zabapdoc_cl_adoc_docx_tpl=>ns_main }"|
                     && ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
                     && ` xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"`
                     && ` xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"`
                     && ` xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">`
                     && |<w:body>{ lv_body }{ section( ) }</w:body></w:document>|.

    DATA(lt_file) = VALUE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file(
            ( name = `[Content_Types].xml`          content = utf8( lv_types ) )
            ( name = `_rels/.rels`                  content = utf8( lv_rels ) )
            ( name = `word/document.xml`            content = utf8( lv_document ) )
            ( name = `word/_rels/document.xml.rels` content = utf8( lv_document_rels ) )
            ( name = `word/styles.xml`              content = utf8( lc_declaration && styles( ) ) ) ).
    DATA(lv_namespaces) = |xmlns:w="{ zabapdoc_cl_adoc_docx_tpl=>ns_main }"|
                       && ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`.
    IF mv_header IS NOT INITIAL.
      INSERT VALUE #( name    = `word/header1.xml`
                      content = utf8( |{ lc_declaration }<w:hdr { lv_namespaces }>{ mv_header }</w:hdr>| ) ) INTO TABLE lt_file.
    ENDIF.
    IF mv_footer IS NOT INITIAL.
      INSERT VALUE #( name    = `word/footer1.xml`
                      content = utf8( |{ lc_declaration }<w:ftr { lv_namespaces }>{ mv_footer }</w:ftr>| ) ) INTO TABLE lt_file.
    ENDIF.
    LOOP AT mt_image INTO ls_image.
      INSERT VALUE #( name    = |word/media/image{ sy-tabix }.{ ls_image-extension }|
                      content = ls_image-content ) INTO TABLE lt_file.
    ENDLOOP.
    IF mt_list IS NOT INITIAL.
      INSERT VALUE #( name    = `word/numbering.xml`
                      content = utf8( lc_declaration && numbering( ) ) ) INTO TABLE lt_file.
    ENDIF.

    TRY.
        result = zabapdoc_cl_adoc_docx_context=>zip_pack( lt_file ).
      CATCH cx_root INTO DATA(lx_zip).
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = `DOCX_CREATE - the ZIP cannot be written`
            previous = lx_zip.
    ENDTRY.

  ENDMETHOD.

  METHOD section.

    " A4: 210 x 297 mm in twentieths of a point; margins of 2.5 cm
    result = `<w:sectPr>`
          && COND string( WHEN mv_header IS NOT INITIAL THEN `<w:headerReference w:type="default" r:id="rIdHeader"/>` )
          && COND string( WHEN mv_footer IS NOT INITIAL THEN `<w:footerReference w:type="default" r:id="rIdFooter"/>` )
          && `<w:pgSz w:w="11906" w:h="16838"/>`
          && `<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="709" w:footer="709" w:gutter="0"/>`
          && `</w:sectPr>`.

  ENDMETHOD.

  METHOD styles.

    " heading n: bold, kept with the next paragraph, outline level n - 1
    DATA(lv_headings) = ``.
    DO 3 TIMES.
      DATA(lv_size) = SWITCH string( sy-index WHEN 1 THEN `32` WHEN 2 THEN `28` ELSE `24` ).
      lv_headings = lv_headings
                 && |<w:style w:type="paragraph" w:styleId="Heading{ sy-index }">|
                 && |<w:name w:val="heading { sy-index }"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>|
                 && |<w:uiPriority w:val="9"/><w:qFormat/>|
                 && |<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="{ sy-index - 1 }"/></w:pPr>|
                 && |<w:rPr><w:b/><w:sz w:val="{ lv_size }"/></w:rPr></w:style>|.
    ENDDO.

    result = |<w:styles xmlns:w="{ zabapdoc_cl_adoc_docx_tpl=>ns_main }">|
          && `<w:docDefaults>`
          && `<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/>`
          && `<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>`
          && `<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault>`
          && `</w:docDefaults>`
          && `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>`
          && `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">`
          && `<w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>`
          && `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>`
          && `<w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/>`
          && `<w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:sz w:val="48"/></w:rPr></w:style>`
          && lv_headings
          && `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/>`
          && `<w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/>`
          && `<w:pPr><w:ind w:left="720"/></w:pPr></w:style>`
          && `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>`
          && `<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>`
          && `<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>`
          && `<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>`
          && `</w:tblCellMar></w:tblPr></w:style>`
          && `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/>`
          && `<w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>`
          && `<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
          && `<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
          && `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
          && `<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
          && `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
          && `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
          && `</w:tblBorders></w:tblPr></w:style>`
          && `</w:styles>`.

  ENDMETHOD.

  METHOD utf8.

    result = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( val ).

  ENDMETHOD.


  METHOD sections.
    result = me.
    LOOP AT blocks INTO DATA(block).
      IF block-title IS NOT INITIAL.
        heading( block-title ).
      ENDIF.
      LOOP AT block-paragraphs INTO DATA(line).
        paragraph( line ).
      ENDLOOP.
      IF block-rows IS NOT INITIAL.
        DATA(nested) = zabapdoc_cl_adoc_docx=>create( ).
        nested->table( block-rows ).
        separate_table( ).
        mv_body = mv_body && `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>`
          && `<w:tblGrid><w:gridCol w:w="9071"/></w:tblGrid><w:tr><w:tc>`
          && nested->mv_body && `<w:p/></w:tc></w:tr></w:tbl>`.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.
