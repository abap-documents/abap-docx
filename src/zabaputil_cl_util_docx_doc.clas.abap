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
