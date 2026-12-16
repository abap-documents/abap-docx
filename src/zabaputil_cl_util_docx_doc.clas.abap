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
"! is text. The methods that add content return the document, so that
"! calls can follow each other: lo_doc->heading( `A` )->paragraph( `B` ).
CLASS zabaputil_cl_util_docx_doc DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.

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
    "! @raising zabaputil_cx_util_docx_error | the alignment is none of cs_alignment
    METHODS paragraph
      IMPORTING
        !text         TYPE clike
        !alignment    TYPE clike OPTIONAL
        !style        TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_doc
      RAISING
        zabaputil_cx_util_docx_error.

    "! Adds a heading.
    "! @parameter text   | the text, with the markup of paragraph( )
    "! @parameter level  | 1 to 3; less is 1, more is 3
    "! @parameter result | the document
    METHODS heading
      IMPORTING
        !text         TYPE clike
        !level        TYPE i DEFAULT 1
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_doc.

    "! Adds a page break: what follows starts on a new page.
    "! @parameter result | the document
    METHODS page_break
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_doc.

    "! The document as DOCX.
    "! @parameter result | the bytes of the package
    "! @raising zabaputil_cx_util_docx_error | the ZIP cannot be written
    METHODS render
      RETURNING
        VALUE(result) TYPE xstring
      RAISING
        zabaputil_cx_util_docx_error.

  PROTECTED SECTION.

  PRIVATE SECTION.

    "! the content of the body, as it is added
    DATA mv_body TYPE string.

    "! A paragraph of WordprocessingML: its properties, then its runs
    CLASS-METHODS p
      IMPORTING
        !runs         TYPE string
        !style        TYPE string OPTIONAL
        !alignment    TYPE string OPTIONAL
      RETURNING
        VALUE(result) TYPE string.

    "! The runs of a text with markup
    CLASS-METHODS runs
      IMPORTING
        !text         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A run of text with its formatting
    CLASS-METHODS run
      IMPORTING
        !text         TYPE string
        !bold         TYPE i
        !italic       TYPE i
        !underline    TYPE i
      RETURNING
        VALUE(result) TYPE string.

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


CLASS zabaputil_cl_util_docx_doc IMPLEMENTATION.

  METHOD paragraph.

    DATA lv_jc TYPE string.

    CASE to_lower( condense( alignment ) ).
      WHEN `` OR cs_alignment-left.
        lv_jc = ``.
      WHEN cs_alignment-center.
        lv_jc = `center`.
      WHEN cs_alignment-right.
        lv_jc = `right`.
      WHEN cs_alignment-justify.
        lv_jc = `both`.
      WHEN OTHERS.
        RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
          EXPORTING
            val = |DOCX_CREATE - the alignment { alignment } is none of left, center, right, justify|.
    ENDCASE.
    mv_body = mv_body && p( runs      = runs( |{ text }| )
                            style     = condense( style )
                            alignment = lv_jc ).
    result = me.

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

  METHOD p.

    DATA(lv_properties) = ``.
    IF style IS NOT INITIAL AND style <> cs_style-normal.
      lv_properties = |<w:pStyle w:val="{ zabaputil_cl_util_docx_context=>c_escape_xml( style ) }"/>|.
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

    DATA(lv_text) = replace( val  = text
                             sub  = |\r\n|
                             with = |\n|
                             occ  = 0 ).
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
                                underline = lv_underline ).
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
                              underline = lv_underline ).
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
    result = |<w:r>{ lv_properties }<w:t xml:space="preserve">{ zabaputil_cl_util_docx_context=>c_escape_xml( text ) }</w:t></w:r>|.

  ENDMETHOD.

  METHOD render.

    CONSTANTS lc_declaration TYPE string VALUE `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`.

    DATA(lv_types) = lc_declaration
                  && `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
                  && |<Default Extension="rels" ContentType="{ zabaputil_cl_util_docx_pkg=>ct_relationships }"/>|
                  && `<Default Extension="xml" ContentType="application/xml"/>`
                  && |<Override PartName="/word/document.xml" ContentType="{ cs_part-ct_main }"/>|
                  && |<Override PartName="/word/styles.xml" ContentType="{ cs_part-ct_styles }"/>|
                  && `</Types>`.
    DATA(lv_rels) = lc_declaration
                 && |<Relationships xmlns="{ zabaputil_cl_util_docx_pkg=>ns_relationships }">|
                 && |<Relationship Id="rId1" Type="{ zabaputil_cl_util_docx_tpl=>cs_rel-office_document }" Target="word/document.xml"/>|
                 && `</Relationships>`.
    DATA(lv_document_rels) = lc_declaration
                          && |<Relationships xmlns="{ zabaputil_cl_util_docx_pkg=>ns_relationships }">|
                          && |<Relationship Id="rId1" Type="{ cs_part-rel_styles }" Target="styles.xml"/>|
                          && `</Relationships>`.
    " a body holds a paragraph at least, as one Word writes does
    DATA(lv_body) = COND string( WHEN mv_body IS INITIAL THEN `<w:p/>` ELSE mv_body ).
    DATA(lv_document) = lc_declaration
                     && |<w:document xmlns:w="{ zabaputil_cl_util_docx_tpl=>ns_main }"|
                     && ` xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
                     && |<w:body>{ lv_body }{ section( ) }</w:body></w:document>|.

    TRY.
        result = zabaputil_cl_util_docx_context=>zip_pack( VALUE #(
            ( name = `[Content_Types].xml`          content = utf8( lv_types ) )
            ( name = `_rels/.rels`                  content = utf8( lv_rels ) )
            ( name = `word/document.xml`            content = utf8( lv_document ) )
            ( name = `word/_rels/document.xml.rels` content = utf8( lv_document_rels ) )
            ( name = `word/styles.xml`              content = utf8( lc_declaration && styles( ) ) ) ) ).
      CATCH cx_root INTO DATA(lx_zip).
        RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
          EXPORTING
            val      = `DOCX_CREATE - the ZIP cannot be written`
            previous = lx_zip.
    ENDTRY.

  ENDMETHOD.

  METHOD section.

    " A4: 210 x 297 mm in twentieths of a point; margins of 2.5 cm
    result = `<w:sectPr>`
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

    result = |<w:styles xmlns:w="{ zabaputil_cl_util_docx_tpl=>ns_main }">|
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

    result = zabaputil_cl_util_docx_context=>conv_get_xstring_by_string( val ).

  ENDMETHOD.

ENDCLASS.
