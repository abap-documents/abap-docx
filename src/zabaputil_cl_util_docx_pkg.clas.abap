"! <p class="shorttext synchronized">docx - the package: ZIP, parts, relationships</p>
"! A package of the Open Packaging Conventions (ECMA-376 Part 2): the ZIP,
"! the parts in it, their content types and their relationships. It knows
"! nothing about Word - a library for another Office format can take it.
"!
"! A part is named as in the ZIP, without a leading slash
"! (word/document.xml); names are compared without regard to case, as the
"! conventions compare them. The relationships of the package itself are
"! those of the part with the empty name. The XML of [Content_Types].xml
"! and of a relationships part is changed where a change needs it and kept
"! as it came in everywhere else; a part that was not changed goes into
"! render( ) byte for byte as load( ) found it.
"!
"! The class also holds the small scanner of XML tags the DOCX classes
"! share: xml_tags( ) finds the tags of a text with their offsets, so that a
"! caller changes a document where it has to and leaves the rest untouched.
CLASS zabaputil_cl_util_docx_pkg DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.

    TYPES:
      "! A part of the package
      BEGIN OF ty_s_part,
        "! the name in the ZIP, without a leading slash: word/document.xml
        name         TYPE string,
        "! the content type [Content_Types].xml gives it - empty when it gives none
        content_type TYPE string,
      END OF ty_s_part,
      ty_t_part TYPE STANDARD TABLE OF ty_s_part WITH EMPTY KEY.

    TYPES:
      "! A relationship of a part
      BEGIN OF ty_s_rel,
        "! the id, unique among the relationships of the part: rId1
        id       TYPE string,
        "! the relationship type, a URI
        type     TYPE string,
        "! the target as it is written: media/image1.png, ../customXml/item1.xml, a URL
        target   TYPE string,
        "! abap_true for TargetMode="External" - a URL, no part of the package
        external TYPE abap_bool,
        "! the name of the target part, resolved against the source; empty for an external target
        part     TYPE string,
      END OF ty_s_rel,
      ty_t_rel TYPE STANDARD TABLE OF ty_s_rel WITH EMPTY KEY.

    TYPES:
      "! A tag of an XML text, found by xml_tags( )
      BEGIN OF ty_s_tag,
        "! where the tag starts: the offset of its &lt;
        offset TYPE i,
        "! its length, from &lt; to &gt; both included
        length TYPE i,
        "! the qualified name as written: w:p, Relationship; empty for kind other
        name   TYPE string,
        "! open, close, empty (&lt;a/&gt;) or other (declaration, comment, CDATA, instruction)
        kind   TYPE string,
      END OF ty_s_tag,
      ty_t_tag TYPE STANDARD TABLE OF ty_s_tag WITH EMPTY KEY.

    CONSTANTS:
      "! the kinds of ty_s_tag
      BEGIN OF cs_kind,
        open  TYPE string VALUE `open`,
        close TYPE string VALUE `close`,
        empty TYPE string VALUE `empty`,
        other TYPE string VALUE `other`,
      END OF cs_kind.

    "! The content types stream of every package (ECMA-376 Part 2, 7.2)
    CONSTANTS content_types TYPE string VALUE `[Content_Types].xml`.

    "! Opens a package.
    "! @parameter val    | the bytes of the ZIP
    "! @parameter result | the package
    "! @raising zabaputil_cx_util_docx_error | the bytes are no ZIP, or it has no [Content_Types].xml
    CLASS-METHODS load
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE REF TO zabaputil_cl_util_docx_pkg
      RAISING
        zabaputil_cx_util_docx_error.

    "! The parts of the package in the order of the ZIP, [Content_Types].xml not among them.
    "! @parameter result | name and content type of every part
    METHODS parts
      RETURNING
        VALUE(result) TYPE ty_t_part.

    "! True when the package has the part.
    "! @parameter name   | the name of the part
    "! @parameter result | abap_true when it is there
    METHODS has
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! The bytes of a part.
    "! @parameter name   | the name of the part, or [Content_Types].xml
    "! @parameter result | its bytes
    "! @raising zabaputil_cx_util_docx_error | the package has no such part
    METHODS get
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE xstring
      RAISING
        zabaputil_cx_util_docx_error.

    "! The text of a part of XML, read as UTF-8.
    "! @parameter name   | the name of the part
    "! @parameter result | its text
    "! @raising zabaputil_cx_util_docx_error | the package has no such part
    METHODS get_text
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE string
      RAISING
        zabaputil_cx_util_docx_error.

    "! The relationships of a part.
    "! @parameter name   | the name of the part; empty for the relationships of the package
    "! @parameter result | the relationships in the order they are written; empty when the part has none
    METHODS rels
      IMPORTING
        !name         TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE ty_t_rel.

    "! The name of the part that holds the relationships of a part.
    "! @parameter name   | the name of the part; empty for the package
    "! @parameter result | word/_rels/document.xml.rels; _rels/.rels for the package
    CLASS-METHODS rels_name
      IMPORTING
        !name         TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE string.

    "! The tags of an XML text, in their order.
    "! Text between the tags is not reported; a comment, a CDATA section,
    "! a declaration or an instruction is one tag of the kind other.
    "! @parameter xml    | the text
    "! @parameter result | offset, length, name and kind of every tag
    "! @raising zabaputil_cx_util_docx_error | a tag is not closed
    CLASS-METHODS xml_tags
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE ty_t_tag
      RAISING
        zabaputil_cx_util_docx_error.

    "! The value of an attribute of a tag, its references resolved.
    "! @parameter tag    | the tag as written: &lt;w:t xml:space="preserve"&gt;
    "! @parameter name   | the qualified name of the attribute: xml:space
    "! @parameter result | the value; empty when the tag has no such attribute
    CLASS-METHODS xml_attr
      IMPORTING
        !tag          TYPE string
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

  PROTECTED SECTION.

  PRIVATE SECTION.

    TYPES:
      BEGIN OF ty_s_entry,
        name    TYPE string,
        content TYPE xstring,
        changed TYPE abap_bool,
      END OF ty_s_entry,
      ty_t_entry TYPE STANDARD TABLE OF ty_s_entry WITH EMPTY KEY.

    DATA mt_entry TYPE ty_t_entry.

    "! The index of a part in mt_entry, 0 when it is not there
    METHODS index
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE i.

    "! The content type of a part: its Override, else the Default of its extension
    METHODS content_type
      IMPORTING
        !name         TYPE string
        !types        TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The folder of a part with its slash: word/ for word/document.xml
    CLASS-METHODS folder
      IMPORTING
        !name         TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! A target resolved against the folder of its source: ../a.xml from word/ is a.xml
    CLASS-METHODS resolve
      IMPORTING
        !source       TYPE string
        !target       TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! The offset behind the end of a tag that starts at offset
    CLASS-METHODS tag_end
      IMPORTING
        !xml          TYPE string
        !offset       TYPE i
      RETURNING
        VALUE(result) TYPE i
      RAISING
        zabaputil_cx_util_docx_error.

ENDCLASS.


CLASS zabaputil_cl_util_docx_pkg IMPLEMENTATION.

  METHOD load.

    DATA lt_file TYPE zabaputil_cl_util_docx_context=>ty_t_zip_file.

    TRY.
        lt_file = zabaputil_cl_util_docx_context=>zip_unpack( val ).
      CATCH cx_root INTO DATA(lx_zip).
        RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
          EXPORTING
            val      = `DOCX_PACKAGE - the data is no ZIP archive`
            previous = lx_zip.
    ENDTRY.

    result = NEW #( ).
    LOOP AT lt_file INTO DATA(ls_file).
      " a folder of the ZIP is no part
      IF substring( val = ls_file-name
                    off = strlen( ls_file-name ) - 1 ) = `/`.
        CONTINUE.
      ENDIF.
      INSERT VALUE #( name    = ls_file-name
                      content = ls_file-content ) INTO TABLE result->mt_entry.
    ENDLOOP.

    IF result->index( content_types ) = 0.
      RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
        EXPORTING
          val = `DOCX_PACKAGE - the archive has no [Content_Types].xml`.
    ENDIF.

  ENDMETHOD.

  METHOD parts.

    DATA(lv_types) = get_text( content_types ).
    LOOP AT mt_entry INTO DATA(ls_entry).
      IF to_lower( ls_entry-name ) = to_lower( content_types ).
        CONTINUE.
      ENDIF.
      INSERT VALUE #( name         = ls_entry-name
                      content_type = content_type( name  = ls_entry-name
                                                   types = lv_types ) ) INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD has.

    result = xsdbool( index( name ) > 0 ).

  ENDMETHOD.

  METHOD get.

    DATA(lv_index) = index( name ).
    IF lv_index = 0.
      RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
        EXPORTING
          val = |DOCX_PACKAGE - the package has no part { name }|.
    ENDIF.
    result = mt_entry[ lv_index ]-content.

  ENDMETHOD.

  METHOD get_text.

    result = zabaputil_cl_util_docx_context=>conv_get_string_by_xstring( get( name ) ).

  ENDMETHOD.

  METHOD rels.

    DATA lv_source TYPE string.

    lv_source = name.
    DATA(lv_rels) = rels_name( lv_source ).
    IF has( lv_rels ) = abap_false.
      RETURN.
    ENDIF.

    DATA(lv_xml) = get_text( lv_rels ).
    LOOP AT xml_tags( lv_xml ) INTO DATA(ls_tag)
         WHERE ( kind = cs_kind-empty OR kind = cs_kind-open ).
      DATA(lv_tag) = substring( val = lv_xml
                                off = ls_tag-offset
                                len = ls_tag-length ).
      " the local name: a prefix is allowed, though nobody writes one
      IF ls_tag-name <> `Relationship` AND NOT ls_tag-name CP `*:Relationship`.
        CONTINUE.
      ENDIF.
      DATA(ls_rel) = VALUE ty_s_rel( id       = xml_attr( tag  = lv_tag
                                                          name = `Id` )
                                     type     = xml_attr( tag  = lv_tag
                                                          name = `Type` )
                                     target   = xml_attr( tag  = lv_tag
                                                          name = `Target` )
                                     external = xsdbool( xml_attr( tag  = lv_tag
                                                                   name = `TargetMode` ) = `External` ) ).
      IF ls_rel-external = abap_false.
        ls_rel-part = resolve( source = lv_source
                               target = ls_rel-target ).
      ENDIF.
      INSERT ls_rel INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD rels_name.

    DATA lv_name TYPE string.

    lv_name = name.
    DATA(lv_folder) = folder( lv_name ).
    result = |{ lv_folder }_rels/{ substring( val = lv_name
                                              off = strlen( lv_folder ) ) }.rels|.

  ENDMETHOD.

  METHOD index.

    DATA(lv_name) = to_lower( name ).
    IF lv_name IS NOT INITIAL AND lv_name(1) = `/`.
      lv_name = substring( val = lv_name
                           off = 1 ).
    ENDIF.
    LOOP AT mt_entry INTO DATA(ls_entry).
      IF to_lower( ls_entry-name ) = lv_name.
        result = sy-tabix.
        RETURN.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD content_type.

    DATA lv_default TYPE string.

    DATA(lv_part) = to_lower( |/{ name }| ).
    DATA(lv_extension) = ``.
    DATA(lv_dot) = find( val  = name
                         sub  = `.`
                         occ  = -1 ).
    IF lv_dot >= 0 AND find( val = name
                             sub = `/`
                             off = lv_dot ) < 0.
      lv_extension = to_lower( substring( val = name
                                          off = lv_dot + 1 ) ).
    ENDIF.

    LOOP AT xml_tags( types ) INTO DATA(ls_tag)
         WHERE ( kind = cs_kind-empty OR kind = cs_kind-open ).
      DATA(lv_tag) = substring( val = types
                                off = ls_tag-offset
                                len = ls_tag-length ).
      IF ls_tag-name = `Override` OR ls_tag-name CP `*:Override`.
        IF to_lower( xml_attr( tag  = lv_tag
                               name = `PartName` ) ) = lv_part.
          result = xml_attr( tag  = lv_tag
                             name = `ContentType` ).
          RETURN.
        ENDIF.
      ELSEIF ( ls_tag-name = `Default` OR ls_tag-name CP `*:Default` ) AND lv_extension IS NOT INITIAL.
        IF to_lower( xml_attr( tag  = lv_tag
                               name = `Extension` ) ) = lv_extension.
          lv_default = xml_attr( tag  = lv_tag
                                 name = `ContentType` ).
        ENDIF.
      ENDIF.
    ENDLOOP.
    result = lv_default.

  ENDMETHOD.

  METHOD folder.

    DATA(lv_slash) = find( val = name
                           sub = `/`
                           occ = -1 ).
    IF lv_slash >= 0.
      result = substring( val = name
                          len = lv_slash + 1 ).
    ENDIF.

  ENDMETHOD.

  METHOD resolve.

    DATA lt_path TYPE string_table.
    DATA lv_path TYPE string.

    IF target IS INITIAL.
      RETURN.
    ENDIF.
    IF target(1) = `/`.
      lv_path = substring( val = target
                           off = 1 ).
    ELSE.
      lv_path = folder( source ) && target.
    ENDIF.

    SPLIT lv_path AT `/` INTO TABLE DATA(lt_segment).
    LOOP AT lt_segment INTO DATA(lv_segment).
      CASE lv_segment.
        WHEN `.` OR ``.
        WHEN `..`.
          IF lines( lt_path ) > 0.
            DELETE lt_path INDEX lines( lt_path ).
          ENDIF.
        WHEN OTHERS.
          INSERT lv_segment INTO TABLE lt_path.
      ENDCASE.
    ENDLOOP.
    result = concat_lines_of( table = lt_path
                              sep   = `/` ).

  ENDMETHOD.

  METHOD xml_tags.

    DATA lv_offset TYPE i.

    DATA(lv_length) = strlen( xml ).
    DO.
      lv_offset = find( val = xml
                        sub = `<`
                        off = lv_offset ).
      IF lv_offset < 0.
        RETURN.
      ENDIF.
      DATA(lv_end) = tag_end( xml    = xml
                              offset = lv_offset ).
      DATA(ls_tag) = VALUE ty_s_tag( offset = lv_offset
                                     length = lv_end - lv_offset ).
      DATA(lv_next) = COND string( WHEN lv_offset + 1 < lv_length
                                   THEN substring( val = xml
                                                   off = lv_offset + 1
                                                   len = 1 ) ).
      IF lv_next = `?` OR lv_next = `!`.
        ls_tag-kind = cs_kind-other.
      ELSE.
        DATA(lv_start) = lv_offset + 1.
        IF lv_next = `/`.
          ls_tag-kind = cs_kind-close.
          lv_start = lv_start + 1.
        ELSEIF substring( val = xml
                          off = lv_end - 2
                          len = 1 ) = `/`.
          ls_tag-kind = cs_kind-empty.
        ELSE.
          ls_tag-kind = cs_kind-open.
        ENDIF.
        DATA(lv_stop) = find_any_of( val = xml
                                     sub = | \t\r\n/>|
                                     off = lv_start ).
        ls_tag-name = substring( val = xml
                                 off = lv_start
                                 len = lv_stop - lv_start ).
      ENDIF.
      INSERT ls_tag INTO TABLE result.
      lv_offset = lv_end.
    ENDDO.

  ENDMETHOD.

  METHOD tag_end.

    DATA lv_close TYPE string.
    DATA lv_at    TYPE i.

    DATA(lv_rest) = strlen( xml ) - offset.
    IF lv_rest >= 4 AND substring( val = xml
                                   off = offset
                                   len = 4 ) = `<!--`.
      lv_close = `-->`.
    ELSEIF lv_rest >= 9 AND substring( val = xml
                                       off = offset
                                       len = 9 ) = `<![CDATA[`.
      lv_close = `]]>`.
    ELSEIF lv_rest >= 2 AND substring( val = xml
                                       off = offset
                                       len = 2 ) = `<?`.
      lv_close = `?>`.
    ENDIF.

    IF lv_close IS NOT INITIAL.
      lv_at = find( val = xml
                    sub = lv_close
                    off = offset + 1 ).
      IF lv_at < 0.
        RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
          EXPORTING
            val = |DOCX_XML - a tag at { offset } is not closed|.
      ENDIF.
      result = lv_at + strlen( lv_close ).
      RETURN.
    ENDIF.

    " a > inside the quotes of an attribute value does not end the tag
    lv_at = offset + 1.
    DO.
      lv_at = find_any_of( val = xml
                           sub = `>"'`
                           off = lv_at ).
      IF lv_at < 0.
        RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
          EXPORTING
            val = |DOCX_XML - a tag at { offset } is not closed|.
      ENDIF.
      DATA(lv_char) = substring( val = xml
                                 off = lv_at
                                 len = 1 ).
      IF lv_char = `>`.
        result = lv_at + 1.
        RETURN.
      ENDIF.
      lv_at = find( val = xml
                    sub = lv_char
                    off = lv_at + 1 ).
      IF lv_at < 0.
        RAISE EXCEPTION TYPE zabaputil_cx_util_docx_error
          EXPORTING
            val = |DOCX_XML - a tag at { offset } is not closed|.
      ENDIF.
      lv_at = lv_at + 1.
    ENDDO.

  ENDMETHOD.

  METHOD xml_attr.

    DATA lv_at TYPE i.

    " behind the name of the tag
    lv_at = find_any_of( val = tag
                         sub = | \t\r\n/>| ).
    IF lv_at < 0.
      RETURN.
    ENDIF.
    DATA(lv_length) = strlen( tag ).
    DO.
      " the next attribute name
      lv_at = find_any_not_of( val = tag
                               sub = | \t\r\n|
                               off = lv_at ).
      IF lv_at < 0 OR lv_at >= lv_length.
        RETURN.
      ENDIF.
      DATA(lv_char) = substring( val = tag
                                 off = lv_at
                                 len = 1 ).
      IF lv_char = `/` OR lv_char = `>` OR lv_char = `?`.
        RETURN.
      ENDIF.
      DATA(lv_equal) = find( val = tag
                             sub = `=`
                             off = lv_at ).
      IF lv_equal < 0.
        RETURN.
      ENDIF.
      DATA(lv_name) = condense( substring( val = tag
                                           off = lv_at
                                           len = lv_equal - lv_at ) ).
      DATA(lv_quote_at) = find_any_of( val = tag
                                       sub = `"'`
                                       off = lv_equal ).
      IF lv_quote_at < 0.
        RETURN.
      ENDIF.
      DATA(lv_quote) = substring( val = tag
                                  off = lv_quote_at
                                  len = 1 ).
      DATA(lv_close) = find( val = tag
                             sub = lv_quote
                             off = lv_quote_at + 1 ).
      IF lv_close < 0.
        RETURN.
      ENDIF.
      IF lv_name = name.
        result = zabaputil_cl_util_docx_context=>c_unescape_xml(
                     substring( val = tag
                                off = lv_quote_at + 1
                                len = lv_close - lv_quote_at - 1 ) ).
        RETURN.
      ENDIF.
      lv_at = lv_close + 1.
    ENDDO.

  ENDMETHOD.

ENDCLASS.
