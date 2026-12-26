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
CLASS zabapdoc_cl_adoc_docx_pkg DEFINITION
  PUBLIC
  FINAL
  CREATE PRIVATE.

  PUBLIC SECTION.
    "! Opt in after filling. Keep images reached from any package or part relationship.
    METHODS prune_media RETURNING VALUE(result) TYPE string_table.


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

    TYPES:
      "! A tag with its place in the tree of the elements, found by xml_nodes( )
      BEGIN OF ty_s_node,
        offset TYPE i,
        length TYPE i,
        name   TYPE string,
        kind   TYPE string,
        "! for an open tag the index of its close tag, for a close tag that of its open tag; 0 if none
        match  TYPE i,
        "! the index of the open tag of the element it stands in; 0 at the top
        parent TYPE i,
      END OF ty_s_node,
      ty_t_node TYPE STANDARD TABLE OF ty_s_node WITH EMPTY KEY.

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
    "! The namespace of a relationships part (ECMA-376 Part 2, 6.5.2.1)
    CONSTANTS ns_relationships TYPE string VALUE `http://schemas.openxmlformats.org/package/2006/relationships`.
    "! The content type of a relationships part (ECMA-376 Part 2, 6.5.2.1)
    CONSTANTS ct_relationships TYPE string VALUE `application/vnd.openxmlformats-package.relationships+xml`.

    "! Opens a package.
    "! @parameter val    | the bytes of the ZIP
    "! @parameter result | the package
    "! @raising zabapdoc_cx_adoc_docx_error | the bytes are no ZIP, or it has no [Content_Types].xml
    CLASS-METHODS load
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE REF TO zabapdoc_cl_adoc_docx_pkg.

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
    "! @raising zabapdoc_cx_adoc_docx_error | the package has no such part
    METHODS get
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE xstring.

    "! The text of a part of XML, read as UTF-8.
    "! @parameter name   | the name of the part
    "! @parameter result | its text
    "! @raising zabapdoc_cx_adoc_docx_error | the package has no such part
    METHODS get_text
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! The relationships of a part.
    "! @parameter name   | the name of the part; empty for the relationships of the package
    "! @parameter result | the relationships in the order they are written; empty when the part has none
    METHODS rels
      IMPORTING
        !name         TYPE clike OPTIONAL
      RETURNING
        VALUE(result) TYPE ty_t_rel.

    "! Replaces the bytes of a part.
    "! @parameter name    | the name of the part, or [Content_Types].xml
    "! @parameter content | the new bytes
    "! @raising zabapdoc_cx_adoc_docx_error | the package has no such part
    METHODS set
      IMPORTING
        !name    TYPE clike
        !content TYPE xstring.

    "! Replaces the text of a part of XML, written as UTF-8.
    "! @parameter name | the name of the part
    "! @parameter text | the new text
    "! @raising zabapdoc_cx_adoc_docx_error | the package has no such part
    METHODS set_text
      IMPORTING
        !name TYPE clike
        !text TYPE string.

    "! Adds a part.
    "! An Override goes into [Content_Types].xml unless the Default of the
    "! extension already gives the content type.
    "! @parameter name         | the name of the new part: word/media/image1.png
    "! @parameter content      | its bytes
    "! @parameter content_type | its content type
    "! @raising zabapdoc_cx_adoc_docx_error | the part is there already, or a name or content type is empty
    METHODS add
      IMPORTING
        !name         TYPE clike
        !content      TYPE xstring
        !content_type TYPE clike.

    "! Adds a relationship to a part.
    "! The relationships part is created when the part has none.
    "! @parameter part     | the source; empty for the package
    "! @parameter type     | the relationship type
    "! @parameter target   | the target as it is written: relative to the folder of the source, or a URL
    "! @parameter external | abap_true for a target outside the package (TargetMode="External")
    "! @parameter result   | the new id, unique among the relationships of the part: rId4
    "! @raising zabapdoc_cx_adoc_docx_error | the source is not in the package, or type or target is empty
    METHODS add_rel
      IMPORTING
        !part         TYPE clike
        !type         TYPE clike
        !target       TYPE clike
        !external     TYPE abap_bool DEFAULT abap_false
      RETURNING
        VALUE(result) TYPE string.

    "! Removes a part with its relationships.
    "! Its Override, its own relationships part and every relationship of
    "! another part that targets it go too.
    "! @parameter name | the name of the part
    "! @raising zabapdoc_cx_adoc_docx_error | the package has no such part, or it is [Content_Types].xml
    METHODS remove
      IMPORTING
        !name TYPE clike.

    "! The package as a ZIP.
    "! [Content_Types].xml is its first file, the parts follow in the order
    "! load( ) found them, the added ones behind them. A part that was not
    "! changed holds the bytes load( ) found.
    "! @parameter result | the bytes of the ZIP
    "! @raising zabapdoc_cx_adoc_docx_error | the ZIP cannot be written
    METHODS render
      RETURNING
        VALUE(result) TYPE xstring.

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
    "! @raising zabapdoc_cx_adoc_docx_error | a tag is not closed
    CLASS-METHODS xml_tags
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE ty_t_tag.

    "! The tags of an XML text with their place in the tree: for every tag the
    "! index of its counterpart (match) and of the element it stands in
    "! (parent). A close tag without its open tag - in a piece of a document -
    "! has no match.
    "! @parameter xml    | the text
    "! @parameter result | the tags of xml_tags( ) with match and parent
    "! @raising zabapdoc_cx_adoc_docx_error | a tag is not closed
    CLASS-METHODS xml_nodes
      IMPORTING
        !xml          TYPE string
      RETURNING
        VALUE(result) TYPE ty_t_node.

    "! The prefix the root element binds to a namespace, with its colon.
    "! @parameter xml       | the text
    "! @parameter namespace | the namespace URI
    "! @parameter fallback  | the prefix when the root does not declare the namespace (a piece of a document)
    "! @parameter result    | w: for xmlns:w="...", empty for xmlns="...", else the fallback
    "! @raising zabapdoc_cx_adoc_docx_error | a tag is not closed
    CLASS-METHODS xml_prefix
      IMPORTING
        !xml          TYPE string
        !namespace    TYPE string
        !fallback     TYPE string OPTIONAL
      RETURNING
        VALUE(result) TYPE string.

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

    "! The name without a leading slash
    CLASS-METHODS plain
      IMPORTING
        !name         TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! The source of a relationships part: word/document.xml for word/_rels/document.xml.rels;
    "! empty for _rels/.rels, and for a name that is no relationships part (is_rels false)
    CLASS-METHODS rels_source
      IMPORTING
        !name    TYPE string
      EXPORTING
        !source  TYPE string
        !is_rels TYPE abap_bool.

    "! The XML with an element put in as the last child of its root
    CLASS-METHODS insert_child
      IMPORTING
        !xml          TYPE string
        !element      TYPE string
      RETURNING
        VALUE(result) TYPE string.

    "! True when a tag has the local name: Override and ct:Override for Override
    CLASS-METHODS is_named
      IMPORTING
        !tag          TYPE ty_s_tag
        !local        TYPE string
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! The XML without the elements of a local name whose attribute has a value
    "! (a name of a part is compared without regard to case, an id with it);
    "! removed tells how many went
    CLASS-METHODS remove_elements
      IMPORTING
        !xml     TYPE string
        !local   TYPE string
        !attr    TYPE string
        !values  TYPE string_table
      EXPORTING
        !result  TYPE string
        !removed TYPE i.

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
        VALUE(result) TYPE i.

ENDCLASS.


CLASS zabapdoc_cl_adoc_docx_pkg IMPLEMENTATION.

  METHOD load.

    DATA lt_file TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.

    TRY.
        lt_file = zabapdoc_cl_adoc_docx_context=>zip_unpack( val ).
      CATCH cx_root INTO DATA(lx_zip).
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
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
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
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
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_PACKAGE - the package has no part { name }|.
    ENDIF.
    result = mt_entry[ lv_index ]-content.

  ENDMETHOD.

  METHOD get_text.

    result = zabapdoc_cl_adoc_docx_context=>conv_get_string_by_xstring( get( name ) ).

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
         WHERE kind = cs_kind-empty OR kind = cs_kind-open.
      DATA(lv_tag) = substring( val = lv_xml
                                off = ls_tag-offset
                                len = ls_tag-length ).
      " the local name: a prefix is allowed, though nobody writes one
      IF is_named( tag   = ls_tag
                   local = `Relationship` ) = abap_false.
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
    DATA(lv_dot) = find( val = name
                         sub = `.`
                         occ = -1 ).
    IF lv_dot >= 0 AND find( val = name
                             sub = `/`
                             off = lv_dot ) < 0.
      lv_extension = to_lower( substring( val = name
                                          off = lv_dot + 1 ) ).
    ENDIF.

    LOOP AT xml_tags( types ) INTO DATA(ls_tag)
         WHERE kind = cs_kind-empty OR kind = cs_kind-open.
      DATA(lv_tag) = substring( val = types
                                off = ls_tag-offset
                                len = ls_tag-length ).
      IF is_named( tag   = ls_tag
                   local = `Override` ) = abap_true.
        IF to_lower( xml_attr( tag  = lv_tag
                               name = `PartName` ) ) = lv_part.
          result = xml_attr( tag  = lv_tag
                             name = `ContentType` ).
          RETURN.
        ENDIF.
      ELSEIF is_named( tag   = ls_tag
                       local = `Default` ) = abap_true AND lv_extension IS NOT INITIAL.
        IF to_lower( xml_attr( tag  = lv_tag
                               name = `Extension` ) ) = lv_extension.
          lv_default = xml_attr( tag  = lv_tag
                                 name = `ContentType` ).
        ENDIF.
      ENDIF.
    ENDLOOP.
    result = lv_default.

  ENDMETHOD.

  METHOD set.

    DATA(lv_index) = index( name ).
    IF lv_index = 0.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_PACKAGE - the package has no part { name }|.
    ENDIF.
    mt_entry[ lv_index ]-content = content.

  ENDMETHOD.

  METHOD set_text.

    set( name    = name
         content = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string( text ) ).

  ENDMETHOD.

  METHOD add.

    DATA(lv_name) = plain( name ).
    IF lv_name IS INITIAL OR content_type IS INITIAL.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_PACKAGE - a part needs a name and a content type`.
    ENDIF.
    IF has( lv_name ) = abap_true.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_PACKAGE - the package has a part { lv_name } already|.
    ENDIF.

    INSERT VALUE #( name    = lv_name
                    content = content ) INTO TABLE mt_entry.

    DATA(lv_types) = get_text( content_types ).
    IF content_type( name  = lv_name
                     types = lv_types ) <> content_type.
      set_text( name = content_types
                text = insert_child( xml     = lv_types
                                     element = |<Override PartName="{ zabapdoc_cl_adoc_docx_context=>c_escape_xml( |/{ lv_name }| ) }"|
                                            && | ContentType="{ zabapdoc_cl_adoc_docx_context=>c_escape_xml( content_type ) }"/>| ) ).
    ENDIF.

  ENDMETHOD.

  METHOD add_rel.

    DATA lv_number TYPE i.
    DATA lv_max    TYPE i.

    DATA(lv_part) = plain( part ).
    IF lv_part IS NOT INITIAL AND has( lv_part ) = abap_false.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_PACKAGE - the package has no part { lv_part }|.
    ENDIF.
    IF type IS INITIAL OR target IS INITIAL.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_PACKAGE - a relationship needs a type and a target`.
    ENDIF.

    DATA(lv_rels) = rels_name( lv_part ).
    IF has( lv_rels ) = abap_false.
      add( name         = lv_rels
           content      = zabapdoc_cl_adoc_docx_context=>conv_get_xstring_by_string(
                              |<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n|
                           && |<Relationships xmlns="{ ns_relationships }"></Relationships>| )
           content_type = ct_relationships ).
    ENDIF.

    " rId and one more than the highest number of an id of that form
    DATA(lt_rel) = rels( lv_part ).
    LOOP AT lt_rel INTO DATA(ls_rel).
      IF strlen( ls_rel-id ) > 3 AND ls_rel-id(3) = `rId`.
        DATA(lv_digits) = substring( val = ls_rel-id
                                     off = 3 ).
        IF lv_digits CO `0123456789` AND strlen( lv_digits ) < 9.
          lv_number = lv_digits.
          IF lv_number > lv_max.
            lv_max = lv_number.
          ENDIF.
        ENDIF.
      ENDIF.
    ENDLOOP.
    DO.
      lv_max = lv_max + 1.
      result = |rId{ lv_max }|.
      IF NOT line_exists( lt_rel[ id = result ] ).
        EXIT.
      ENDIF.
    ENDDO.

    DATA(lv_element) = |<Relationship Id="{ result }" Type="{ zabapdoc_cl_adoc_docx_context=>c_escape_xml( type ) }"|
                    && | Target="{ zabapdoc_cl_adoc_docx_context=>c_escape_xml( target ) }"|
                    && COND string( WHEN external = abap_true THEN ` TargetMode="External"` ) && `/>`.
    set_text( name = lv_rels
              text = insert_child( xml     = get_text( lv_rels )
                                   element = lv_element ) ).

  ENDMETHOD.

  METHOD remove.

    DATA lv_source  TYPE string.
    DATA lv_is_rels TYPE abap_bool.
    DATA lv_xml     TYPE string.
    DATA lv_removed TYPE i.
    DATA lt_id      TYPE string_table.

    DATA(lv_index) = index( name ).
    IF lv_index = 0.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |DOCX_PACKAGE - the package has no part { name }|.
    ENDIF.
    DATA(lv_name) = mt_entry[ lv_index ]-name.
    IF to_lower( lv_name ) = to_lower( content_types ).
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_PACKAGE - [Content_Types].xml cannot be removed`.
    ENDIF.
    DELETE mt_entry INDEX lv_index.

    " its Override
    remove_elements( EXPORTING xml     = get_text( content_types )
                               local   = `Override`
                               attr    = `PartName`
                               values  = VALUE #( ( |/{ lv_name }| ) )
                     IMPORTING result  = lv_xml
                               removed = lv_removed ).
    IF lv_removed > 0.
      set_text( name = content_types
                text = lv_xml ).
    ENDIF.

    " its own relationships
    DATA(lv_rels) = rels_name( lv_name ).
    IF has( lv_rels ) = abap_true.
      remove( lv_rels ).
    ENDIF.

    " the relationships of other parts that target it
    LOOP AT mt_entry INTO DATA(ls_entry).
      rels_source( EXPORTING name    = ls_entry-name
                   IMPORTING source  = lv_source
                             is_rels = lv_is_rels ).
      IF lv_is_rels = abap_false.
        CONTINUE.
      ENDIF.
      CLEAR lt_id.
      LOOP AT rels( lv_source ) INTO DATA(ls_rel) WHERE external = abap_false.
        IF to_lower( ls_rel-part ) = to_lower( lv_name ).
          INSERT ls_rel-id INTO TABLE lt_id.
        ENDIF.
      ENDLOOP.
      IF lt_id IS INITIAL.
        CONTINUE.
      ENDIF.
      remove_elements( EXPORTING xml     = get_text( ls_entry-name )
                                 local   = `Relationship`
                                 attr    = `Id`
                                 values  = lt_id
                       IMPORTING result  = lv_xml
                                 removed = lv_removed ).
      set_text( name = ls_entry-name
                text = lv_xml ).
    ENDLOOP.

  ENDMETHOD.

  METHOD render.

    DATA lt_file TYPE zabapdoc_cl_adoc_docx_context=>ty_t_zip_file.

    DATA(lv_types) = index( content_types ).
    INSERT VALUE #( name    = mt_entry[ lv_types ]-name
                    content = mt_entry[ lv_types ]-content ) INTO TABLE lt_file.
    LOOP AT mt_entry INTO DATA(ls_entry).
      IF sy-tabix <> lv_types.
        INSERT VALUE #( name    = ls_entry-name
                        content = ls_entry-content ) INTO TABLE lt_file.
      ENDIF.
    ENDLOOP.

    TRY.
        result = zabapdoc_cl_adoc_docx_context=>zip_pack( lt_file ).
      CATCH cx_root INTO DATA(lx_zip).
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = `DOCX_PACKAGE - the ZIP cannot be written`
            previous = lx_zip.
    ENDTRY.

  ENDMETHOD.

  METHOD plain.

    result = name.
    IF result IS NOT INITIAL AND result(1) = `/`.
      result = substring( val = result
                          off = 1 ).
    ENDIF.

  ENDMETHOD.

  METHOD rels_source.

    CLEAR source.
    is_rels = abap_false.
    DATA(lv_lower) = to_lower( name ).
    IF lv_lower NP `*.rels`.
      RETURN.
    ENDIF.
    DATA(lv_folder) = folder( name ).
    DATA(lv_length) = strlen( lv_folder ).
    IF lv_length < 6 OR to_lower( substring( val = lv_folder
                                             off = lv_length - 6 ) ) <> `_rels/`.
      RETURN.
    ENDIF.
    IF lv_length > 6 AND substring( val = lv_folder
                                    off = lv_length - 7
                                    len = 1 ) <> `/`.
      RETURN.
    ENDIF.
    DATA(lv_file) = substring( val = name
                               off = strlen( lv_folder ) ).
    source = substring( val = lv_folder
                        len = strlen( lv_folder ) - 6 )
          && substring( val = lv_file
                        len = strlen( lv_file ) - 5 ).
    is_rels = abap_true.

  ENDMETHOD.

  METHOD insert_child.

    DATA(lt_tag) = xml_tags( xml ).
    " the root: the first open or empty tag; its close tag is the last one
    LOOP AT lt_tag INTO DATA(ls_root) WHERE kind = cs_kind-open OR kind = cs_kind-empty.
      EXIT.
    ENDLOOP.
    IF ls_root IS INITIAL.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `DOCX_XML - the part has no root element`.
    ENDIF.

    IF ls_root-kind = cs_kind-empty.
      " <Types .../> becomes <Types ...>element</Types>: the tag without its />
      DATA(lv_open) = substring( val = xml
                                 off = ls_root-offset
                                 len = ls_root-length - 2 ).
      result = substring( val = xml
                          len = ls_root-offset )
            && lv_open && `>` && element && |</{ ls_root-name }>|
            && substring( val = xml
                          off = ls_root-offset + ls_root-length ).
      RETURN.
    ENDIF.

    DATA(lv_index) = lines( lt_tag ).
    WHILE lv_index > 0.
      DATA(ls_close) = lt_tag[ lv_index ].
      IF ls_close-kind = cs_kind-close AND ls_close-name = ls_root-name.
        result = substring( val = xml
                            len = ls_close-offset )
              && element
              && substring( val = xml
                            off = ls_close-offset ).
        RETURN.
      ENDIF.
      lv_index = lv_index - 1.
    ENDWHILE.
    RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
      EXPORTING
        val = |DOCX_XML - the root element { ls_root-name } is not closed|.

  ENDMETHOD.

  METHOD is_named.

    result = xsdbool( tag-name = local OR tag-name CP |*:{ local }| ).

  ENDMETHOD.

  METHOD remove_elements.

    DATA lt_value TYPE string_table.
    DATA lv_from  TYPE i.

    result = ``.
    removed = 0.
    DATA(lv_any_case) = xsdbool( attr = `PartName` ).
    LOOP AT values INTO DATA(lv_value).
      INSERT COND string( WHEN lv_any_case = abap_true THEN to_lower( lv_value ) ELSE lv_value ) INTO TABLE lt_value.
    ENDLOOP.

    DATA(lt_tag) = xml_tags( xml ).
    DATA(lv_index) = 0.
    WHILE lv_index < lines( lt_tag ).
      lv_index = lv_index + 1.
      DATA(ls_tag) = lt_tag[ lv_index ].
      IF ( ls_tag-kind <> cs_kind-open AND ls_tag-kind <> cs_kind-empty ) OR is_named( tag   = ls_tag
                                                                                       local = local ) = abap_false.
        CONTINUE.
      ENDIF.
      DATA(lv_attr) = xml_attr( tag  = substring( val = xml
                                                  off = ls_tag-offset
                                                  len = ls_tag-length )
                                name = attr ).
      IF lv_any_case = abap_true.
        lv_attr = to_lower( lv_attr ).
      ENDIF.
      IF NOT line_exists( lt_value[ table_line = lv_attr ] ).
        CONTINUE.
      ENDIF.
      DATA(lv_end) = ls_tag-offset + ls_tag-length.
      IF ls_tag-kind = cs_kind-open.
        " to its close tag: these elements hold no element of their name
        WHILE lv_index < lines( lt_tag ).
          lv_index = lv_index + 1.
          IF lt_tag[ lv_index ]-kind = cs_kind-close AND lt_tag[ lv_index ]-name = ls_tag-name.
            lv_end = lt_tag[ lv_index ]-offset + lt_tag[ lv_index ]-length.
            EXIT.
          ENDIF.
        ENDWHILE.
      ENDIF.
      result = result && substring( val = xml
                                    off = lv_from
                                    len = ls_tag-offset - lv_from ).
      lv_from = lv_end.
      removed = removed + 1.
    ENDWHILE.
    result = result && substring( val = xml
                                  off = lv_from ).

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
    LOOP AT lt_segment INTO DATA(lv_segment) WHERE table_line <> `.` AND table_line <> ``.
      IF lv_segment <> `..`.
        INSERT lv_segment INTO TABLE lt_path.
      ELSEIF lt_path IS NOT INITIAL.
        DELETE lt_path INDEX lines( lt_path ).
      ENDIF.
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
      CASE lv_next.
        WHEN `?` OR `!`.
          ls_tag-kind = cs_kind-other.
        WHEN `/`.
          ls_tag-kind = cs_kind-close.
        WHEN OTHERS.
          ls_tag-kind = COND #( WHEN substring( val = xml
                                                off = lv_end - 2
                                                len = 1 ) = `/` THEN cs_kind-empty
                                ELSE cs_kind-open ).
      ENDCASE.
      IF ls_tag-kind <> cs_kind-other.
        DATA(lv_start) = lv_offset + COND i( WHEN ls_tag-kind = cs_kind-close THEN 2 ELSE 1 ).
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
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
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
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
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
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = |DOCX_XML - a tag at { offset } is not closed|.
      ENDIF.
      lv_at = lv_at + 1.
    ENDDO.

  ENDMETHOD.

  METHOD xml_nodes.

    DATA lt_stack TYPE STANDARD TABLE OF i WITH EMPTY KEY.

    LOOP AT xml_tags( xml ) INTO DATA(ls_tag).
      DATA(lv_index) = sy-tabix.
      DATA(ls_node) = VALUE ty_s_node( offset = ls_tag-offset
                                       length = ls_tag-length
                                       name   = ls_tag-name
                                       kind   = ls_tag-kind
                                       parent = COND #( WHEN lt_stack IS NOT INITIAL
                                                        THEN lt_stack[ lines( lt_stack ) ] ) ).
      CASE ls_tag-kind.
        WHEN cs_kind-open.
          INSERT lv_index INTO TABLE lt_stack.
        WHEN cs_kind-close.
          IF lt_stack IS NOT INITIAL AND result[ lt_stack[ lines( lt_stack ) ] ]-name = ls_tag-name.
            DATA(lv_open) = lt_stack[ lines( lt_stack ) ].
            DELETE lt_stack INDEX lines( lt_stack ).
            ls_node-match = lv_open.
            ls_node-parent = result[ lv_open ]-parent.
            result[ lv_open ]-match = lv_index.
          ENDIF.
      ENDCASE.
      INSERT ls_node INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD xml_prefix.

    " the root, when it declares the namespace; the fallback for a piece
    result = fallback.
    LOOP AT xml_tags( xml ) INTO DATA(ls_tag)
         WHERE kind = cs_kind-open OR kind = cs_kind-empty.
      DATA(lv_tag) = substring( val = xml
                                off = ls_tag-offset
                                len = ls_tag-length ).
      IF find( val = lv_tag
               sub = namespace ) < 0.
        RETURN.
      ENDIF.
      " xmlns:w="..." or xmlns="..."
      DATA(lv_at) = 0.
      DO.
        lv_at = find( val = lv_tag
                      sub = `xmlns`
                      off = lv_at ).
        IF lv_at < 0.
          EXIT.
        ENDIF.
        DATA(lv_equal) = find( val = lv_tag
                               sub = `=`
                               off = lv_at ).
        DATA(lv_name) = condense( substring( val = lv_tag
                                             off = lv_at
                                             len = lv_equal - lv_at ) ).
        IF xml_attr( tag  = lv_tag
                     name = lv_name ) = namespace.
          result = COND #( WHEN lv_name = `xmlns` THEN ``
                           ELSE substring( val = lv_name
                                           off = 6 ) && `:` ).
          RETURN.
        ENDIF.
        lv_at = lv_equal.
      ENDDO.
      RETURN.
    ENDLOOP.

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
        result = zabapdoc_cl_adoc_docx_context=>c_unescape_xml(
                     substring( val = tag
                                off = lv_quote_at + 1
                                len = lv_close - lv_quote_at - 1 ) ).
        RETURN.
      ENDIF.
      lv_at = lv_close + 1.
    ENDDO.

  ENDMETHOD.


  METHOD prune_media.
    DATA used TYPE SORTED TABLE OF string WITH UNIQUE KEY table_line.
    DATA owner TYPE string.
    DATA is_relationship TYPE abap_bool.
    DATA(entries) = parts( ).
    LOOP AT entries INTO DATA(entry).
      rels_source( EXPORTING name = entry-name IMPORTING source = owner is_rels = is_relationship ).
      IF is_relationship = abap_false.
        CONTINUE.
      ENDIF.
      LOOP AT rels( owner ) INTO DATA(link) WHERE external = abap_false.
        IF link-type = zabapdoc_cl_adoc_docx_tpl=>cs_rel-image AND owner CP `word/*.xml` AND has( owner ) = abap_true.
          DATA(xml) = get_text( owner ).
          IF xml NS link-id AND xml NS `&#`.
            CONTINUE.
          ENDIF.
        ENDIF.
        INSERT to_lower( link-part ) INTO TABLE used.
      ENDLOOP.
    ENDLOOP.
    LOOP AT entries INTO entry WHERE name CP `word/media/*` AND content_type CP `image/*`.
      IF NOT line_exists( used[ table_line = to_lower( entry-name ) ] ).
        INSERT entry-name INTO TABLE result.
      ENDIF.
    ENDLOOP.
    LOOP AT result INTO DATA(candidate).
      remove( candidate ).
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.
