CLASS zabapdoc_cl_adoc_docx_context DEFINITION
  PUBLIC
  CREATE PUBLIC.

  PUBLIC SECTION.

    " abap-util - a wrapper around the SAP environment for ABAP Cloud & Standard ABAP
    " origin: https://github.com/abap-util/technical-api
    " license: MIT.

    CONSTANTS:
      BEGIN OF cs_ui5_msg_type,
        e TYPE string VALUE `Error` ##NO_TEXT,
        s TYPE string VALUE `Success` ##NO_TEXT,
        w TYPE string VALUE `Warning` ##NO_TEXT,
        i TYPE string VALUE `Information` ##NO_TEXT,
      END OF cs_ui5_msg_type.

    " Environment-abstracted character/format constants. Callers must read
    " these from z2ui5_cl_util instead of referencing cl_abap_char_utilities /
    " cl_abap_format directly, so the dependency on those SAP standard classes
    " lives in exactly one place (this class' class_constructor) and can be
    " ported once for non-ABAP runtimes (e.g. transpiled JS).
    CLASS-DATA cv_char_util_newline        TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_char_util_cr_lf          TYPE c LENGTH 2 READ-ONLY.
    CLASS-DATA cv_char_util_horizontal_tab TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_char_util_charsize       TYPE i          READ-ONLY.
    CLASS-DATA cv_format_e_xml_attr             TYPE i          READ-ONLY.

    " RTTI type-kind / kind / visibility constants, so callers can branch on
    " stored type_kind/kind fields without referencing cl_abap_typedescr /
    " cl_abap_objectdescr directly.
    CLASS-DATA cv_typedescr_typekind_table   TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_dref    TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_oref    TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_struct1 TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_struct2 TYPE c LENGTH 1 READ-ONLY.

    " the three elementary kinds whose JSON form is not their ABAP form
    " (ISO date/time strings, ISO timestamps) - what a caller converting a
    " scalar between the two representations has to branch on
    CLASS-DATA cv_typedescr_typekind_date    TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_time    TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_packed  TYPE c LENGTH 1 READ-ONLY.

    " a float, which a JSON writer never quotes (it IS a double, see
    " rtti_check_wide_number)
    CLASS-DATA cv_typedescr_typekind_float   TYPE c LENGTH 1 READ-ONLY.

    " the elementary kinds a caller has to tell apart to write a value into
    " a file and to read it back (the XLSX reader and writer): text, a
    " NUMC with its leading zeros, bytes
    CLASS-DATA cv_typedescr_typekind_char    TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_num     TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_string  TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_hex     TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_typekind_xstring TYPE c LENGTH 1 READ-ONLY.

    CLASS-DATA cv_typedescr_kind_struct      TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_kind_elem        TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_typedescr_kind_ref         TYPE c LENGTH 1 READ-ONLY.
    CLASS-DATA cv_objectdescr_public         TYPE c LENGTH 1 READ-ONLY.

    "! Fills the class data with the constants of cl_abap_char_utilities,
    "! cl_abap_typedescr and the other SAP classes the methods read
    CLASS-METHODS class_constructor.

    TYPES:
      BEGIN OF ty_s_name_value,
        n TYPE string,
        v TYPE string,
      END OF ty_s_name_value.
    TYPES ty_t_name_value TYPE STANDARD TABLE OF ty_s_name_value WITH DEFAULT KEY.

    TYPES:
      BEGIN OF ty_s_msg,
        text       TYPE string,
        id         TYPE string,
        no         TYPE string,
        type       TYPE string,
        v1         TYPE string,
        v2         TYPE string,
        v3         TYPE string,
        v4         TYPE string,
        timestampl TYPE timestampl,
        t_meta     TYPE ty_t_name_value,
      END OF ty_s_msg,
      ty_t_msg TYPE STANDARD TABLE OF ty_s_msg WITH DEFAULT KEY.

    TYPES:
      BEGIN OF ty_s_msg_box,
        text    TYPE string,
        type    TYPE string,
        title   TYPE string,
        details TYPE string,
        skip    TYPE abap_bool,
      END OF ty_s_msg_box.

    "! Maps a SAP message type (E, A, X, W, S, I) to the UI5 message type
    "! @parameter val    | the SAP message type, upper or lower case, blanks around it ignored
    "! @parameter result | the UI5 type: Error for E, A and X, Warning for W, Success for S, Information for I and for anything else
    CLASS-METHODS ui5_get_msg_type
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! Renders messages of any kind as type, title and text of a message box; skip if none is a message.
    "! Type and title come from the most severe message. One message is
    "! the text; several give the headline `N Messages found:` as text
    "! and an HTML list of all texts as details. A plain text counts as
    "! one message of type information. Messages without a text are
    "! dropped.
    "! @parameter val    | any data msg_get_t reads: an exception, a message structure or table, a log object, a plain text
    "! @parameter result | type error, warning, success or information, title the same capitalized; with skip = abap_true all other fields are empty
    CLASS-METHODS ui5_msg_box_format
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE ty_s_msg_box.

    "! Everything a message box can be built from that is NOT a message.
    "! ui5_msg_box_format( ) is asked first and answers `skip` when nothing
    "! it was handed is a message - this is what runs then, so that a box
    "! the caller asked for always has something to show: a character value
    "! (its own text, markup moved into the details), a number, a table, a
    "! nested structure or tree, an object, a data reference. `text` gets a
    "! one-line headline, `details` the data itself rendered as HTML.
    "! Complex data that is initial answers `skip` - a call over an empty
    "! table stays as silent as it is over an empty message table.
    "! A character value never answers skip, not even an empty one - text
    "! is then empty. type and title are left to the caller.
    "! @parameter val    | any data: a text, a number, a structure, a table, an object or a data reference
    "! @parameter result | text and details filled, type and title always empty; skip = abap_true when there is nothing to show
    CLASS-METHODS ui5_data_box_format
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE ty_s_msg_box.

    "! Reads the messages out of any data (exception, BAPIRET, SYMSG, BAL, T100, tables of them) as one table.
    "! A plain text becomes one message with that text and no type. A
    "! filled structure always gives one row, also when it has no message
    "! component - its text is then empty. A message with class and
    "! number but no text gets its text from the message class.
    "! @parameter val    | an exception, a message structure (BAPIRET2, SYMSG, ...), a table of them, a log object or a plain text
    "! @parameter val2   | fallback, read only when val gives no message - e.g. a default text
    "! @parameter result | one row per message; empty for initial data, numbers, data references and object references that are not bound
    CLASS-METHODS msg_get_t
      IMPORTING
        !val          TYPE any
        !val2         TYPE any OPTIONAL
      RETURNING
        VALUE(result) TYPE ty_t_msg.

    " depth guards the mutual recursion between these two (an include whose
    " expansion reaches itself would otherwise be an unbounded stack).
    " Optional and last in the list, so every existing caller is unaffected
    "! Components of an included structure, includes resolved recursively.
    "! Raises when the type is no structure and when the includes nest
    "! more than 16 levels deep.
    "! @parameter type   | the description of the include: the type of a component whose as_include is abap_true
    "! @parameter depth  | the include level reached so far - leave it at 0; more than 16 raises
    "! @parameter result | the components of the include, its own includes replaced by their components with the RENAMING suffix added to the names
    CLASS-METHODS rtti_get_t_attri_by_include
      IMPORTING
        !type         TYPE REF TO cl_abap_datadescr
        depth         TYPE i DEFAULT 0
      RETURNING
        VALUE(result) TYPE abap_component_tab.

    "! Resolves the includes of a component table recursively, at most 16 levels deep.
    "! Raises when the includes go deeper than 16 levels (a cyclic
    "! include) and for an include whose type is no structure.
    "! @parameter val    | the component table of a structure descriptor (get_components), its includes not yet resolved
    "! @parameter depth  | the include level reached - leave it at 0, the recursion counts it up itself
    "! @parameter result | the components with every include replaced by its own; the suffix of an include is added to their names
    CLASS-METHODS expand_components
      IMPORTING
        val           TYPE abap_component_tab
        depth         TYPE i DEFAULT 0
      RETURNING
        VALUE(result) TYPE abap_component_tab.

    "! Dereferences a reference to a data reference; initial if it is not bound
    "! @parameter val    | a data reference that points to another data reference
    "! @parameter result | the data reference val points to - a reference, not a copy of a value; initial when val is not bound
    CLASS-METHODS unassign_data
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE REF TO data.

    "! Class name of an object reference.
    "! Never raises.
    "! @parameter val    | the object reference; an unbound one gives an empty name
    "! @parameter result | the class name without the CLASS= prefix of the absolute name
    CLASS-METHODS rtti_get_classname_by_ref
      IMPORTING
        val           TYPE REF TO object
      RETURNING
        VALUE(result) TYPE string.

    "! Current UTC timestamp, long form
    "! @parameter result | the current moment in UTC, as YYYYMMDDhhmmss with seven decimals
    CLASS-METHODS time_get_timestampl
      RETURNING
        VALUE(result) TYPE timestampl.

    "! Subtracts seconds from a timestamp.
    "! Raises for a time stamp that is no valid point in time.
    "! @parameter time    | the time stamp to go back from, e.g. of time_get_timestampl
    "! @parameter seconds | the number of whole seconds to go back
    "! @parameter result  | the time stamp that many seconds earlier
    CLASS-METHODS time_subtract_seconds
      IMPORTING
        !time         TYPE timestampl
        !seconds      TYPE i
      RETURNING
        VALUE(result) TYPE timestampl.

    "! Removes leading and trailing blanks and tabs - line breaks stay
    "! @parameter val    | the text, or any value that converts to a string; a string keeps its trailing blanks until here
    "! @parameter result | val without the blanks and tabs at both ends; the ones inside stay, a line break stays too
    CLASS-METHODS c_trim
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    "! All attributes of an object, public or not, with their type descriptions.
    "! Raises for a reference that is not bound.
    "! @parameter val    | a bound object reference
    "! @parameter result | the attributes table of the class description as RTTI holds it, not filtered by visibility here
    CLASS-METHODS rtti_get_t_attri_by_oref
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE abap_attrdescr_tab.

    "! Components of a structure, a table line or a reference to one, includes resolved.
    "! Raises for a reference that is not bound, for includes nested
    "! more than 16 levels deep and for a value that is no structure and
    "! no table of structures - an elementary value, a table of them.
    "! The result is cached per type.
    "! @parameter val    | a structure, an internal table with a structured line, or a bound data reference to one of the two
    "! @parameter result | the components, each include replaced by its components with the RENAMING suffix added to the names
    CLASS-METHODS rtti_get_t_attri_by_any
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE cl_abap_structdescr=>component_table.

    "! Type kind of a data object (cl_abap_typedescr=>typekind_*)
    "! @parameter val    | any data object; only its type is looked at, a reference is not followed
    "! @parameter result | the type kind as cl_abap_datadescr - get_data_type_kind gives it for val
    CLASS-METHODS rtti_get_type_kind
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    "! True if the data object is character-like
    "! @parameter val    | any data object; only its type is looked at
    "! @parameter result | abap_true for the type kinds c, string, n, d and t; abap_false for every other kind
    CLASS-METHODS rtti_check_clike
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! whether a type kind is a number: i, int1, int2, int8, p, f,
    "! decfloat16, decfloat34 - the one list the number checks share. int8
    "! by its value `8`, a constant lower releases do not have. Public for
    "! a caller that holds the type kind of a component, not its value
    "! @parameter val    | the type kind, as rtti_get_type_kind or the type_kind of a type description gives it
    "! @parameter result | abap_false for every other kind - numeric text (n) and the generic decfloat kind are no numbers here
    CLASS-METHODS rtti_check_typekind_number
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! Adds seconds to a timestamp.
    "! Raises for a time stamp that is no valid point in time.
    "! @parameter time    | the time stamp to start from, e.g. of time_get_timestampl
    "! @parameter seconds | the number of whole seconds to add
    "! @parameter result  | the time stamp that many seconds later
    CLASS-METHODS time_add_seconds
      IMPORTING
        !time         TYPE timestampl
        !seconds      TYPE i
      RETURNING
        VALUE(result) TYPE timestampl.

    "! Parses a date given as text in the format named (default YYYY-MM-DD).
    "! Never raises. The result is not checked for a date that exists:
    "! day 31 of month 02 comes back as it was written.
    "! @parameter val    | the date as text; with separators it is read part by part (5.3.2024), a time behind it is ignored
    "! @parameter format | the letters Y, M and D in upper case give the order and the lengths (YYYY, MM or M, DD or D - one letter reads one or two digits of a part); every other character is ignored
    "! @parameter result | initial when the text has fewer digits than the format or a part longer than the format allows, and for a format without a year of four digits, a month and a day
    CLASS-METHODS conv_string_to_date
      IMPORTING
        val           TYPE clike
        format        TYPE clike DEFAULT `YYYY-MM-DD`
      RETURNING
        VALUE(result) TYPE d.

    "! True if the text is a date of the calendar in the format named.
    "! Never raises: whatever cannot be read as a date in this format is
    "! abap_false.
    "! @parameter val    | the date as text; with separators a day or a month may have one digit (`5.3.2024`), digits in one run are as many as the format has letters
    "! @parameter format | the pattern of Y, M and D in upper case, e.g. `DD.MM.YYYY` or `YYYYMMDD`; any other character is a separator
    "! @parameter result | abap_false for a day or a month the calendar does not have (30 February), for the year 0 and for a text that is no date
    CLASS-METHODS check_is_date_valid
      IMPORTING
        val           TYPE clike
        format        TYPE clike DEFAULT `YYYY-MM-DD`
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! True if the system is ABAP Cloud - decided once by whether the classic DDIC can be described.
    "! Never raises.
    "! @parameter result | abap_true on ABAP Cloud, abap_false on a system with the classic DDIC
    CLASS-METHODS check_abap_cloud
      RETURNING
        VALUE(result) TYPE abap_bool.

    " the system fields sy_get hands out, in the types SYST gives them
    TYPES:
      BEGIN OF ty_s_sy,
        datum TYPE d,
        uzeit TYPE t,
        uname TYPE c LENGTH 12,
        sysid TYPE c LENGTH 8,
        saprl TYPE c LENGTH 4,
      END OF ty_s_sy.

    " THE one place that reads a system field for its VALUE - date, time,
    " user, system id, release. Every other class asks here
    " (sy_get( )-uname), for two reasons: ABAP for Cloud Development reports
    " the old system fields on every statement that names one ("The old
    " variant of SY-DATUM should not be used ..."), so one reader is one
    " finding per field instead of one per use; and the day one of them
    " has to come from another API, it changes here and nowhere else.
    " Not meant: sy-subrc, sy-tabix and sy-index - those are the result of
    " the statement before them and have to be read where it stands
    "! Date, time, user, system id and release of the current session.
    "! Never raises.
    "! @parameter result | datum, uzeit, uname, sysid and saprl as sy has them at the call
    CLASS-METHODS sy_get
      RETURNING
        VALUE(result) TYPE ty_s_sy.

    "! Creates a UUID, 32 characters (cl_system_uuid, then GUID_CREATE).
    "! Raises when neither CL_SYSTEM_UUID nor GUID_CREATE gives a UUID.
    "! @parameter result | the UUID as 32 characters without hyphens
    CLASS-METHODS uuid_get_c32
      RETURNING
        VALUE(result) TYPE string.

    "! Decodes base64 text to binary.
    "! Never raises: where the system has no base64 class the text is
    "! decoded in plain ABAP, up to the first character that is no
    "! base64.
    "! @parameter val    | the base64 text; line breaks and blanks in it are ignored
    "! @parameter result | the decoded bytes
    CLASS-METHODS conv_decode_x_base64
      IMPORTING
        val           TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

    "! Converts UTF-8 binary to text.
    "! Raises when the bytes are no valid UTF-8 (INVALID_UTF8) and when
    "! the system has no code page conversion class
    "! (UNSUPPORTED_CODEPAGE_API).
    "! @parameter val    | the bytes of a text in UTF-8
    "! @parameter result | the text the bytes stand for; empty for no bytes
    CLASS-METHODS conv_get_string_by_xstring
      IMPORTING
        val           TYPE xstring
      RETURNING
        VALUE(result) TYPE string.

    "! Converts text to UTF-8 binary.
    "! Raises only when neither CL_ABAP_CONV_CODEPAGE nor
    "! CL_ABAP_CONV_OUT_CE can convert on the system
    "! (UNSUPPORTED_CODEPAGE_API).
    "! @parameter val    | the text; an empty text gives no bytes
    "! @parameter result | the bytes of the text in UTF-8, without a byte order mark
    CLASS-METHODS conv_get_xstring_by_string
      IMPORTING
        val           TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

    " abap_true for values that can be rendered into a text without a
    " conversion dump - the elementary types. Anything structured (struct,
    " table, reference) must be excluded before a generic `|{ val }|`.
    "! True if the value can go into a string template - character-like, hex or numeric.
    "! Never raises.
    "! @parameter val    | any data object; only its type is looked at, not its content
    "! @parameter result | abap_true for c, n, d, t, string, x and the numeric types; abap_false for xstring, structures, tables and references
    CLASS-METHODS rtti_check_printable
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE abap_bool.

    " The source-code position an exception was raised at, as
    " `<program> / <include> / line <n>`; empty when the runtime supplies
    " none. Wraps cx_root->get_source_position so the dependency on the SAP
    " standard exception API stays inside this class. This is what identifies
    " the failing method for exceptions that carry no text of their own -
    " a CX_SY_MOVE_CAST_ERROR only says which types did not match, the
    " position says where.
    "! Program, include and line where an exception was raised.
    "! Never raises: the result is empty for a reference that is not
    "! bound, when the runtime supplies no position and in the transpiled
    "! runtime (sy-saprl OPEN).
    "! @parameter val    | the exception; a reference that is not bound gives an empty result
    "! @parameter result | program / include / line n - the include only when it differs from the program; empty when no position is known
    CLASS-METHODS error_get_source_position
      IMPORTING
        val           TYPE REF TO cx_root
      RETURNING
        VALUE(result) TYPE string.

    " Every public, non-static, non-constant attribute of an exception that
    " has a printable value - the class-specific payload the text alone does
    " not carry (source/target type of a cast error, the offending value of a
    " conversion error, DB object of an SQL error, ...). The general cx_root
    " attributes (PREVIOUS, TEXTID, IS_RESUMABLE, KERNEL_ERRID) are skipped -
    " the caller renders them itself or they carry no information.
    "! Public attributes of an exception object as name / value rows.
    "! Lists only instance attributes with a non-initial character-like,
    "! numeric or hex value; PREVIOUS, TEXTID, IS_RESUMABLE and
    "! KERNEL_ERRID are left out. Never raises: the result is empty for a
    "! reference that is not bound and for a class that cannot be
    "! described.
    "! @parameter val    | the exception; a reference that is not bound gives an empty result
    "! @parameter result | n the attribute name, v its value as trimmed text; empty when no attribute has a value
    CLASS-METHODS error_get_attributes
      IMPORTING
        val           TYPE REF TO cx_root
      RETURNING
        VALUE(result) TYPE ty_t_name_value.

    "! The rank of a message type, the worse the higher: E, A and X 4, W 3,
    "! S 2, I 1, anything else 0
    "! @parameter val    | the message type, upper or lower case, blanks around it ignored
    "! @parameter result | the rank, 0 to 4; 0 also for an empty value
    CLASS-METHODS msg_get_type_rank
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE i.

    "! Sets one message component (id, no, type, text, v1..4, ...) by its name in a ty_s_msg message.
    "! Also maps ARBGB, TXTNR, NO, M_SEVERITY and TIME_STMP. Never
    "! raises: a TIME_STMP value that is no number leaves the timestamp
    "! empty.
    "! @parameter name   | the component name in upper case: ID, MSGID, NUMBER, MSGNO, TYPE, MSGTY, MESSAGE, TEXT, MESSAGE_V1, MSGV1, V1 and the like
    "! @parameter val    | the value of that component; a table, a structure or a reference is ignored
    "! @parameter msg    | the message built so far; it comes back with the one component set
    "! @parameter result | msg with the component set; msg unchanged for a name that is no message component
    CLASS-METHODS msg_map
      IMPORTING
        name          TYPE clike
        val           TYPE data
        msg           TYPE ty_s_msg
      RETURNING
        VALUE(result) TYPE ty_s_msg.

    " ========== XLSX / ZIP ==========

    TYPES:
      BEGIN OF ty_s_zip_file,
        name    TYPE string,
        content TYPE xstring,
      END OF ty_s_zip_file.
    TYPES ty_t_zip_file TYPE STANDARD TABLE OF ty_s_zip_file WITH DEFAULT KEY.

    "! Packs files (name, content) into a ZIP archive.
    "! Raises when CL_ABAP_ZIP is missing or cannot build the archive.
    "! @parameter files  | one row per file: name is the file name in the archive, content its bytes
    "! @parameter result | the bytes of the archive
    CLASS-METHODS zip_pack
      IMPORTING
        !files        TYPE ty_t_zip_file
      RETURNING
        VALUE(result) TYPE xstring.

    "! Unpacks a ZIP archive into files (name, content).
    "! Raises ZIP_PARSE_ERROR for data that does not start with PK, for a
    "! broken archive and when one file cannot be unpacked - then no file
    "! comes back at all.
    "! @parameter val    | the bytes of the archive, starting with PK
    "! @parameter result | one row per file with name and content; empty for an archive without files
    CLASS-METHODS zip_unpack
      IMPORTING
        !val          TYPE xstring
      RETURNING
        VALUE(result) TYPE ty_t_zip_file.

    "! Escapes a text for HTML.
    "! Escapes the ampersand, both angle brackets, the double quote and
    "! the single quote - as the entities amp, lt, gt and quot and the
    "! character reference #39. Never raises.
    "! @parameter val    | the text
    "! @parameter result | the text with the five characters escaped; a line break and every other character stay as they are
    CLASS-METHODS c_escape_html
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! Escape a text for an XML attribute value: `&`, `<`, `>`, `"` as
    "! entities, LF, CR and TAB as character references (attribute-value
    "! normalization would turn them into blanks), and the control
    "! characters XML 1.0 forbids outright dropped. Degrades when the
    "! codepage API is missing - see the method.
    "! The two non-characters U+FFFE and U+FFFF are dropped as well.
    "! Never raises: on a system without a codepage API the forbidden
    "! characters are not dropped, everything else is escaped all the
    "! same.
    "! @parameter val    | the text
    "! @parameter result | the escaped value, without quotes around it; the apostrophe stays as it is
    CLASS-METHODS c_escape_xml
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! The text of an XML text node or attribute value with its references
    "! resolved: the five named entities (&lt; &gt; &amp; &quot; &apos;)
    "! and every character reference, decimal (&#10;) or hex (&#xA;) - the
    "! counterpart of c_escape_xml. One pass from left to right, so an
    "! escaped reference stays what it was (`&amp;lt;` is `&lt;`). A
    "! reference it does not know, or one that names no character XML
    "! allows, stays as it is written.
    "! Never raises: on a system without a codepage API a character
    "! reference stays as it is written, the five named entities are
    "! resolved all the same.
    "! @parameter val    | the escaped text; the names of the entities count in lower case only, the x of a hex reference in either case
    "! @parameter result | val as it is when it holds no reference
    CLASS-METHODS c_unescape_xml
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    "! Rounds a number to a number of decimals (half up by default).
    "! Never raises. UP rounds away from zero and DOWN toward zero;
    "! HALF_UP and HALF_DOWN decide the tie by the absolute value, so
    "! -2.5 gives -3 and -2.
    "! @parameter val      | the number to round
    "! @parameter decimals | the decimals to keep; 0 and any negative value round to a whole number
    "! @parameter mode     | one of HALF_UP, HALF_DOWN, HALF_EVEN, UP, DOWN, CEILING, FLOOR, upper or lower case; any other name rounds half up
    "! @parameter result   | the rounded number; 0 without a sign when it rounds to zero
    CLASS-METHODS num_round
      IMPORTING
        val           TYPE decfloat34
        decimals      TYPE i DEFAULT 0
        mode          TYPE clike DEFAULT `HALF_UP`
      RETURNING
        VALUE(result) TYPE decfloat34.

    "! Number of decimals of a currency.
    "! Never raises: 2 for a currency without an entry and for an empty
    "! key. The answer of currency_get_decimals - where the table cannot
    "! be read, the decimals of its built-in ISO 4217 list.
    "! @parameter val    | the currency key, upper or lower case
    "! @parameter result | the decimals of TCURX, of I_Currency on ABAP Cloud; 2 when the currency has no entry
    CLASS-METHODS cur_get_decimals
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE i.

    "! Converts an amount from the internal two-decimal form to the decimals of its currency.
    "! Never raises: a currency the system does not list counts as two
    "! decimals and leaves the amount unchanged.
    "! @parameter val      | the amount as the database keeps it, with two decimals
    "! @parameter currency | the currency key; read for its decimals only when decimals is negative; empty counts as two decimals
    "! @parameter decimals | the decimals of the currency when the caller knows them; negative (default -1) reads them with cur_get_decimals
    "! @parameter result   | val times 10 to the power of (2 - decimals); val unchanged for a currency with two decimals
    CLASS-METHODS cur_amount_to_external
      IMPORTING
        val           TYPE decfloat34
        currency      TYPE clike OPTIONAL
        decimals      TYPE i DEFAULT -1
      RETURNING
        VALUE(result) TYPE decfloat34.

    "! A value as the current user reads it: a date or a time in the
    "! user's format (DATE = USER, TIME = USER), a number with the user's
    "! separators (NUMBER = USER). With a currency the value is an amount
    "! as the database keeps it (two decimals, cur_amount_to_external) and
    "! is shown with the currency's decimals; with a unit a quantity is
    "! shown with the unit's decimals, or without the zeros at its end
    "! when the unit is not known. decimals overrides both. A text, or a
    "! number of a type that is no number, comes back as it is, and so
    "! does a number of more than 31 digits with its decimals.
    "! Never raises. With a currency or a unit it reads their decimals
    "! from the database (TCURX, else I_CURRENCY; T006, or
    "! I_UNITOFMEASURE on ABAP Cloud).
    "! @parameter val      | a date, a time, a number or a text holding a number; an initial date, an empty text or a text of blanks gives an empty result
    "! @parameter currency | the currency key, upper or lower case; a currency the system does not list counts as two decimals
    "! @parameter unit     | the unit of measure, upper or lower case; only used when no currency is given
    "! @parameter decimals | the decimals to show, at most 14; negative (default -1): by the currency, by the unit, else as the value has
    "! @parameter result   | the text; empty for an initial date, for an empty text and for a text of blanks
    CLASS-METHODS conv_get_text_by_user
      IMPORTING
        val           TYPE any
        currency      TYPE clike OPTIONAL
        unit          TYPE clike OPTIONAL
        decimals      TYPE i DEFAULT -1
      RETURNING
        VALUE(result) TYPE string.

    "! A UTC time stamp as an ISO 8601 instant, `YYYY-MM-DDTHH:MM:SSZ` -
    "! `0000-00-00T00:00:00Z` for an initial one and for one that is no
    "! valid point in time. Statement for statement what
    "! z2ui5_cl_ajson's lcl_abap_to_json=>format_timestamp does, because a
    "! caller writes it into a document next to what ajson wrote
    "! (z2ui5_cl_ui5_srv_model=>json_row): the two must not differ in a
    "! single character, whatever the platform makes of an odd value.
    "! Never raises: the return code of the conversion is not checked.
    "! @parameter val    | the UTC time stamp in whole seconds, YYYYMMDDhhmmss
    "! @parameter result | always 20 characters, e.g. 2026-11-23T14:05:09Z
    CLASS-METHODS time_get_iso_by_stamp
      IMPORTING
        val           TYPE timestamp
      RETURNING
        VALUE(result) TYPE string.

    "! The decimals of a currency: TCURX on premise, I_Currency on ABAP
    "! Cloud - 2 for one the system does not list (SAP's rule: a currency
    "! without an entry has two).
    "! Never raises. Where the table cannot be read the decimals come
    "! from a built-in ISO 4217 list: 0 for JPY, KRW and the like, 3 for
    "! BHD, KWD and the like, else 2.
    "! @parameter currency | the currency key, upper or lower case; an empty key gives 2
    "! @parameter result   | the decimals; 2 when the currency has no entry
    CLASS-METHODS currency_get_decimals
      IMPORTING
        currency      TYPE clike
      RETURNING
        VALUE(result) TYPE i.

    "! The decimals a unit of measure is shown with: T006-DECAN on premise,
    "! I_UnitOfMeasure on ABAP Cloud - -1 for a unit the system does not
    "! list, or that cannot be read.
    "! Never raises.
    "! @parameter unit   | the internal unit key, upper or lower case; an empty key gives -1
    "! @parameter result | the decimals for display; -1 when the unit is not known
    CLASS-METHODS unit_get_decimals
      IMPORTING
        unit          TYPE clike
      RETURNING
        VALUE(result) TYPE i.

    "! The UTC time stamp of a point in time in RFC 3339 / ISO 8601 form:
    "! 2026-03-29T14:05:09Z, 2026-03-29T16:05:09.25+02:00.
    "! Raises for a text of another form, for a date or time that does not
    "! exist and for a text without zone - Z or an offset - because the
    "! point in time is not known without one.
    "! @parameter val    | the text; T or a blank between date and time, z for Z, an offset as +hh:mm, +hhmm or +hh, a fraction of up to seven digits (more are cut)
    "! @parameter result | the time stamp in UTC, the fraction kept
    CLASS-METHODS time_get_stampl_by_iso
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE timestampl.

  PROTECTED SECTION.

    " Whether an elementary type can carry more significant digits than the
    " 15 a double keeps - a packed number longer than 8 bytes (more than 15
    " digits: TZNTSTMPL, DEC 21), an int8 and both decfloats. A JSON reader
    " that parses numbers into doubles (every browser) rounds such a value;
    " a JSON writer quotes it when its text needs the digits. A float is no
    " wide number - it IS a double - and a timestamp is not asked: it
    " travels as ISO text (json_kind U / L)
    CLASS-METHODS rtti_check_wide_number
      IMPORTING
        val           TYPE REF TO cl_abap_datadescr
      RETURNING
        VALUE(result) TYPE abap_bool.

    CLASS-METHODS msg_get_internal
      IMPORTING
        val           TYPE any
        " the RAP-shape check of a structure is a property of its TYPE - a
        " table decides it once for its rows (msg_get_internal_tab) and hands
        " the answer down, instead of asking for every row
        iv_check_rap  TYPE abap_bool DEFAULT abap_true
      RETURNING
        VALUE(result) TYPE ty_t_msg.

    CLASS-METHODS msg_get_by_oref
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE ty_t_msg.

    CLASS-METHODS check_is_rap_struct
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE abap_bool.

    CLASS-METHODS msg_get_rap
      IMPORTING
        val           TYPE any
        entity_name   TYPE string OPTIONAL
      RETURNING
        VALUE(result) TYPE ty_t_msg.

    CLASS-METHODS msg_get_rap_row
      IMPORTING
        val         TYPE any
        entity_name TYPE string OPTIONAL
      EXPORTING
        messages    TYPE ty_t_msg
        is_row      TYPE abap_bool.

    CLASS-METHODS msg_get_rap_element
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS msg_get_rap_state_area
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS msg_get_rap_action
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS msg_get_rap_pid
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS msg_get_rap_cid
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS msg_get_rap_tky
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS msg_get_rap_flatten
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS get_comp_str
      IMPORTING
        val           TYPE any
        comp          TYPE clike
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS scan_flag_prefix
      IMPORTING
        val           TYPE any
        prefix        TYPE clike
      RETURNING
        VALUE(result) TYPE string_table.

    CLASS-METHODS msg_get_rap_meta
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE ty_t_name_value.

    CLASS-METHODS msg_get_rap_fail_text
      IMPORTING
        cause         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    " The base value of an IF_ABAP_BEHV=>T_FAIL_CAUSE value, from its name;
    " -1 for a name this release does not know.
    CLASS-METHODS msg_get_rap_cause_value
      IMPORTING
        name          TYPE clike
      RETURNING
        VALUE(result) TYPE i.

    " What a rendered box stays inside. A data dump is a diagnostic, not a
    " report: a message box that carries 10.000 rows or follows a reference
    " graph until it runs out of stack helps nobody, and the roundtrip pays
    " for every character of it. Both limits are announced in the output
    " rather than applied silently.
    CONSTANTS cv_data_max_rows  TYPE i VALUE 100.
    CONSTANTS cv_data_max_depth TYPE i VALUE 5.
    " the headline is one line of a message box - what does not fit there is
    " in the details anyway
    CONSTANTS cv_data_max_text  TYPE i VALUE 200.

    "! Render any value into the HTML fragment the box details show. Depth
    "! is the recursion level, checked against cv_data_max_depth.
    CLASS-METHODS data_render
      IMPORTING
        val           TYPE any
        depth         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS data_render_tab
      IMPORTING
        val           TYPE any
        depth         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS data_render_struc
      IMPORTING
        val           TYPE any
        depth         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS data_render_oref
      IMPORTING
        val           TYPE any
        depth         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS data_render_dref
      IMPORTING
        val           TYPE any
        depth         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    "! One named value as a list item - the shape a component of a
    "! structure and an attribute of an object both take.
    CLASS-METHODS data_render_item
      IMPORTING
        name          TYPE clike
        val           TYPE any
        depth         TYPE i
      RETURNING
        VALUE(result) TYPE string.

    "! The one line the box shows without the details being opened.
    CLASS-METHODS data_get_headline
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    "! Any elementary value as its text, and never an exception.
    CLASS-METHODS data_get_string
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE string.

    "! The text of an exception object, empty for every other object.
    CLASS-METHODS data_get_exc_text
      IMPORTING
        val           TYPE REF TO object
      RETURNING
        VALUE(result) TYPE string.

    CLASS-METHODS html_get_list
      IMPORTING
        items         TYPE string_table
        ordered       TYPE abap_bool DEFAULT abap_false
      RETURNING
        VALUE(result) TYPE string.

    "! Does this text carry HTML markup?
    CLASS-METHODS html_check
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! HTML as the plain text behind it, capped at cv_data_max_text.
    CLASS-METHODS html_get_plain
      IMPORTING
        val           TYPE clike
      RETURNING
        VALUE(result) TYPE string.

  PRIVATE SECTION.

    CLASS-METHODS conv_decode_x_base64_abap
      IMPORTING
        val           TYPE string
      RETURNING
        VALUE(result) TYPE xstring.

    " the character set c_escape_xml guards against, concatenated once per
    " roll area instead of once per attribute value. Lazily filled on first
    " use - a public class_constructor is the alternative and a known trap
    CLASS-DATA gv_xml_escape_specials TYPE string.
    CLASS-DATA gv_xml_escape_controls TYPE string.

    TYPES:
      BEGIN OF ty_s_attri_cache,
        absolute_name TYPE string,
        o_struct      TYPE REF TO cl_abap_structdescr,
        t_attri       TYPE cl_abap_structdescr=>component_table,
      END OF ty_s_attri_cache.

    CLASS-DATA mt_attri_cache TYPE HASHED TABLE OF ty_s_attri_cache WITH UNIQUE KEY absolute_name.

    CLASS-DATA gv_check_cloud TYPE abap_bool.
    CLASS-DATA gv_check_cloud_cached TYPE abap_bool.

    " Guards uuid_get_c32 against re-entering itself through the exception it
    " raises (zabapdoc_cx_adoc_docx_error reads a uuid for its full report).
    CLASS-DATA gv_uuid_failed TYPE abap_bool.

    CLASS-METHODS check_msg_container
      IMPORTING
        val           TYPE any
      RETURNING
        VALUE(result) TYPE abap_bool.

    "! the public attributes of an object that carry a message part (TEXT,
    "! TYPE, MSGV1 ...), mapped over is_msg - see msg_map
    CLASS-METHODS msg_get_by_oref_attri
      IMPORTING
        io_obj        TYPE REF TO object
        is_msg        TYPE ty_s_msg
      RETURNING
        VALUE(result) TYPE ty_s_msg.

    "! the rows of a table, the RAP shape decided on the first structured row
    CLASS-METHODS msg_get_internal_tab
      IMPORTING
        it_tab        TYPE ANY TABLE
      RETURNING
        VALUE(result) TYPE ty_t_msg.

    " the decimals of a currency by ISO 4217 - for a system whose currency
    " table cannot be read
    CLASS-METHODS currency_iso_decimals
      IMPORTING
        currency      TYPE string
      RETURNING
        VALUE(result) TYPE i.

    " codepage: the IANA name CL_ABAP_CONV_CODEPAGE takes; encoding: the
    " name or SAP code page number CL_ABAP_CONV_IN_CE takes. invalid is set
    " when a converter ran and rejected the bytes; no converter at all
    " raises UNSUPPORTED_CODEPAGE_API.
    CLASS-METHODS conv_get_string_by_xstring_cp
      IMPORTING
        val      TYPE xstring
        codepage TYPE string
        encoding TYPE string
      EXPORTING
        result   TYPE string
        invalid  TYPE abap_bool.

    " the character one reference of c_unescape_xml stands for - name is
    " what stands between `&` and `;` - empty when it names none
    CLASS-METHODS c_unescape_xml_reference
      IMPORTING
        name          TYPE string
      RETURNING
        VALUE(result) TYPE string.

ENDCLASS.

CLASS zabapdoc_cl_adoc_docx_context IMPLEMENTATION.

  METHOD class_constructor.

    cv_char_util_newline        = cl_abap_char_utilities=>newline.
    cv_char_util_cr_lf          = cl_abap_char_utilities=>cr_lf.
    cv_char_util_horizontal_tab = cl_abap_char_utilities=>horizontal_tab.
    cv_char_util_charsize       = cl_abap_char_utilities=>charsize.
    cv_format_e_xml_attr        = cl_abap_format=>e_xml_attr.

    cv_typedescr_typekind_table      = cl_abap_typedescr=>typekind_table.
    cv_typedescr_typekind_dref       = cl_abap_typedescr=>typekind_dref.
    cv_typedescr_typekind_oref       = cl_abap_typedescr=>typekind_oref.
    cv_typedescr_typekind_struct1    = cl_abap_typedescr=>typekind_struct1.
    cv_typedescr_typekind_struct2    = cl_abap_typedescr=>typekind_struct2.
    cv_typedescr_typekind_date       = cl_abap_typedescr=>typekind_date.
    cv_typedescr_typekind_time       = cl_abap_typedescr=>typekind_time.
    cv_typedescr_typekind_packed     = cl_abap_typedescr=>typekind_packed.
    cv_typedescr_typekind_float      = cl_abap_typedescr=>typekind_float.
    cv_typedescr_typekind_char       = cl_abap_typedescr=>typekind_char.
    cv_typedescr_typekind_num        = cl_abap_typedescr=>typekind_num.
    cv_typedescr_typekind_string     = cl_abap_typedescr=>typekind_string.
    cv_typedescr_typekind_hex        = cl_abap_typedescr=>typekind_hex.
    cv_typedescr_typekind_xstring    = cl_abap_typedescr=>typekind_xstring.
    cv_typedescr_kind_struct         = cl_abap_typedescr=>kind_struct.
    cv_typedescr_kind_elem           = cl_abap_typedescr=>kind_elem.
    cv_typedescr_kind_ref            = cl_abap_typedescr=>kind_ref.
    cv_objectdescr_public            = cl_abap_objectdescr=>public.

  ENDMETHOD.

  METHOD c_trim.
      DATA lv_before LIKE result.

    result = val.
    " spaces and tabs alternate at either end (`\t \tx`) - one pass of each
    " leaves the inner layer standing, so strip until nothing changes. No
    " fixed number of passes: ten left the eleventh layer of a padded value
    " standing. Every pass that changes something shortens the string, so
    " the loop ends
    DO.
      lv_before = result.
      result = shift_left( shift_right( result ) ).
      result = shift_right( val = result
                            sub = cv_char_util_horizontal_tab ).
      result = shift_left( val = result
                           sub = cv_char_util_horizontal_tab ).
      IF result = lv_before.
        EXIT.
      ENDIF.
    ENDDO.

  ENDMETHOD.

  METHOD rtti_get_classname_by_ref.

    " an unbound reference has no class - answer with an empty name instead
    " of letting the RTTI call fail. Callers ask this while rendering (error
    " context, response header), where a half-built object graph is normal
    IF val IS NOT BOUND.
      RETURN.
    ENDIF.

    result = substring_after( val = cl_abap_classdescr=>get_class_name( val )
                              sub = `\CLASS=` ).

  ENDMETHOD.

  METHOD rtti_get_type_kind.

    result = cl_abap_datadescr=>get_data_type_kind( val ).

  ENDMETHOD.

  METHOD rtti_get_t_attri_by_include.

    " `type` IS the include's descriptor - the component the caller took it
    " from (as_include = abap_true) carries the structure descriptor, and
    " RTTI descriptors are singletons. It used to be re-described by name,
    " an RTTI lookup per include on the binding path that could only hand
    " back the object already in hand - or fail for a local include type
    " whose absolute name does not resolve, where the direct cast cannot
    DATA sdescr TYPE REF TO cl_abap_structdescr.
        DATA lx_cast TYPE REF TO cx_sy_move_cast_error.
    TRY.
        sdescr ?= type.
      CATCH cx_sy_move_cast_error INTO lx_cast.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = |Include type '{ type->absolute_name }' is not a structure|
            previous = lx_cast.
    ENDTRY.
    result = expand_components( val   = sdescr->get_components( )
                                depth = depth ).

  ENDMETHOD.

  METHOD expand_components.
    DATA temp1 LIKE LINE OF val.
    DATA lr_comp LIKE REF TO temp1.
        DATA lt_include TYPE abap_component_tab.
          DATA temp2 LIKE LINE OF lt_include.
          DATA lr_include LIKE REF TO temp2.

    " see the declaration: bounded so a cyclic include chain surfaces as a
    " readable error instead of a stack-overflow dump. 16 nested include
    " levels is far beyond any real DDIC structure
    IF depth > 16.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `RTTI_INCLUDE_RECURSION - include expansion exceeded 16 levels (cyclic include?)`.
    ENDIF.

    LOOP AT val REFERENCE INTO lr_comp.
      IF lr_comp->as_include = abap_true.
        " INCLUDE ... RENAMING WITH SUFFIX: the structure's components are
        " named <component><suffix>, and every nested level adds its own -
        " the bare include names do not exist on the structure, so a
        " binding path or ASSIGN COMPONENT built from them fails
        lt_include = rtti_get_t_attri_by_include( type  = lr_comp->type
                                                        depth = depth + 1 ).
        IF lr_comp->suffix IS NOT INITIAL.
          LOOP AT lt_include REFERENCE INTO lr_include.
            lr_include->name = lr_include->name && lr_comp->suffix.
          ENDLOOP.
        ENDIF.
        INSERT LINES OF lt_include INTO TABLE result.
      ELSE.
        INSERT lr_comp->* INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD rtti_get_t_attri_by_oref.

    DATA lo_descr TYPE REF TO cl_abap_typedescr.
    DATA temp3 TYPE REF TO cl_abap_classdescr.

    " describe_by_object_ref raises the classic exception REFERENCE_IS_INITIAL
    " for an initial reference - called functionally that is a runtime error no
    " CATCH reaches
    cl_abap_objectdescr=>describe_by_object_ref( EXPORTING  p_object_ref         = val
                                                 RECEIVING p_descr_ref           = lo_descr
                                                 EXCEPTIONS reference_is_initial = 1
                                                            OTHERS               = 2 ).
    IF sy-subrc <> 0.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `RTTI_REFERENCE_IS_INITIAL`.
    ENDIF.
    temp3 ?= lo_descr.
    result = temp3->attributes.

  ENDMETHOD.

  METHOD rtti_get_t_attri_by_any.

    DATA lo_struct        TYPE REF TO cl_abap_structdescr.
    DATA lo_type          TYPE REF TO cl_abap_typedescr.
    " declared, not CONV string( ) - see error_get_attributes
    DATA lv_absolute_name TYPE string.
            DATA temp4 TYPE REF TO cl_abap_structdescr.
            DATA temp5 TYPE REF TO cl_abap_structdescr.
            DATA temp1 TYPE REF TO cl_abap_tabledescr.
        DATA lx_cast TYPE REF TO cx_sy_move_cast_error.
    FIELD-SYMBOLS <ls_attri_cache> TYPE zabapdoc_cl_adoc_docx_context=>ty_s_attri_cache.
      DATA temp6 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_attri_cache.

    " describe_by_data never fails for a data object, and the reference case
    " is the one branch. The fallback chain that used to sit here - a second
    " describe_by_data_ref, then describe_by_name( val ) - could rescue no
    " input: the first only re-raised what the branch above had raised, and
    " a data object is no type name
    lo_type = cl_abap_typedescr=>describe_by_data( val ).
    IF lo_type->kind = cl_abap_typedescr=>kind_ref.
      " REFERENCE_IS_INITIAL - see rtti_get_t_attri_by_oref
      cl_abap_typedescr=>describe_by_data_ref( EXPORTING  p_data_ref           = val
                                               RECEIVING p_descr_ref           = lo_type
                                               EXCEPTIONS reference_is_initial = 1
                                                          OTHERS               = 2 ).
      IF sy-subrc <> 0.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = `RTTI_REFERENCE_IS_INITIAL`.
      ENDIF.
    ENDIF.

    " a scalar, a table of scalars and a reference to one have no
    " components: the failing cast leaves as the exception of this catalog,
    " not as CX_SY_MOVE_CAST_ERROR
    TRY.
        CASE lo_type->kind.
          WHEN cl_abap_typedescr=>kind_struct.
            temp4 ?= lo_type.
            lo_struct = temp4.
          WHEN cl_abap_typedescr=>kind_table.
            temp1 ?= lo_type.
            temp5 ?= temp1->get_table_line_type( ).
            lo_struct = temp5.
          WHEN OTHERS.
            lo_struct ?= lo_type.
        ENDCASE.
      CATCH cx_sy_move_cast_error INTO lx_cast.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = `RTTI_GET_T_ATTRI_BY_ANY: val is no structure and no table of structures`
            previous = lx_cast.
    ENDTRY.

    " descriptor instances are singletons per type, so the identity check
    " guards against absolute names reused by other (local/anonymous) types
    lv_absolute_name = lo_struct->absolute_name.
    READ TABLE mt_attri_cache WITH KEY absolute_name = lv_absolute_name ASSIGNING <ls_attri_cache>.
    IF <ls_attri_cache> IS ASSIGNED AND <ls_attri_cache>-o_struct = lo_struct.
      result = <ls_attri_cache>-t_attri.
      RETURN.
    ENDIF.

    result = expand_components( lo_struct->get_components( ) ).

    IF <ls_attri_cache> IS ASSIGNED.
      <ls_attri_cache>-o_struct = lo_struct.
      <ls_attri_cache>-t_attri  = result.
    ELSE.
      CLEAR temp6.
      temp6-absolute_name = lv_absolute_name.
      temp6-o_struct = lo_struct.
      temp6-t_attri = result.
      INSERT temp6 INTO TABLE mt_attri_cache.
    ENDIF.

  ENDMETHOD.

  METHOD time_get_timestampl.
    GET TIME STAMP FIELD result.
  ENDMETHOD.

  METHOD time_subtract_seconds.
        DATA lx_root TYPE REF TO cx_root.

    TRY.
        result = cl_abap_tstmp=>subtractsecs( tstmp = time
                                              secs  = seconds ).
      CATCH cx_root INTO lx_root.
        " what the class raises for a time stamp that is none
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            previous = lx_root.
    ENDTRY.

  ENDMETHOD.

  METHOD unassign_data.

    FIELD-SYMBOLS <unassign> TYPE any.

    " IS ASSIGNED, not sy-subrc: on some runtimes ASSIGN ref->* of an
    " unbound reference leaves sy-subrc untouched, so a stale value from an
    " earlier statement decided the answer - a stale 4 read as "not
    " assigned" and a stale 0 let the initial field symbol through. The
    " symbol is declared fresh in this method and assigned exactly once, so
    " no UNASSIGN is needed before the test
    ASSIGN val->* TO <unassign>.
    IF <unassign> IS NOT ASSIGNED.
      RETURN.
    ENDIF.
    result = <unassign>.

  ENDMETHOD.

  METHOD msg_get_t.

    result = msg_get_internal( val ).
    IF result IS INITIAL AND val2 IS NOT INITIAL.
      result = msg_get_internal( val2 ).
    ENDIF.

  ENDMETHOD.

  METHOD rtti_check_clike.

    CASE rtti_get_type_kind( val ).
      " typekind_clike/_csequence are generic kinds of formal parameters and
      " can never be returned for a concrete data object - list the concrete
      " character-like kinds (c, string, n, d, t) instead
      WHEN cl_abap_datadescr=>typekind_char OR
          cl_abap_datadescr=>typekind_string OR
          cl_abap_datadescr=>typekind_num OR
          cl_abap_datadescr=>typekind_date OR
          cl_abap_datadescr=>typekind_time.
        result = abap_true.
    ENDCASE.

  ENDMETHOD.

  METHOD rtti_check_printable.
    DATA lv_type_kind TYPE string.
    DATA temp1 TYPE xsdboolean.

    IF rtti_check_clike( val ) = abap_true.
      result = abap_true.
      RETURN.
    ENDIF.

    lv_type_kind = rtti_get_type_kind( val ).
    temp1 = boolc( lv_type_kind = cl_abap_datadescr=>typekind_hex
OR rtti_check_typekind_number( lv_type_kind ) = abap_true ).
    result = temp1.

  ENDMETHOD.

  METHOD error_get_source_position.

    " typed like the EXPORTING parameters of get_source_position (syrepid is
    " CHAR40) - they are passed by reference, so a string would not be
    " type-compatible here
    DATA lv_program TYPE c LENGTH 40.
    DATA lv_include TYPE c LENGTH 40.
    DATA lv_line    TYPE i.

    IF val IS NOT BOUND.
      RETURN.
    ENDIF.

    " open-abap - the transpiled JS runtime behind the node tests - implements
    " get_source_position by reading a field that only the RAISE statement
    " writes, and fails with a JS TypeError for every other exception (a
    " runtime-thrown one, or one built with NEW). That error is not an ABAP
    " exception, so the TRY below cannot intercept it and the caller would go
    " down instead of reporting the error it was diagnosing. sy-saprl is
    " `OPEN` on that runtime and a real release everywhere else.
    IF sy_get( )-saprl = `OPEN`.
      RETURN.
    ENDIF.

    TRY.
        val->get_source_position( IMPORTING program_name = lv_program
                                            include_name = lv_include
                                            source_line  = lv_line ).
      CATCH cx_root ##NO_HANDLER.
        " never let the diagnostic be the reason a caller fails
    ENDTRY.

    IF lv_program IS INITIAL AND lv_line IS INITIAL.
      RETURN.
    ENDIF.

    result = c_trim( lv_program ).
    " the include is the interesting part for a class (...CM001 = the method
    " that raised); repeating it when it equals the program adds nothing
    IF lv_include IS NOT INITIAL AND lv_include <> lv_program.
      result = |{ result } / { c_trim( lv_include ) }|.
    ENDIF.
    IF lv_line IS NOT INITIAL.
      result = |{ result } / line { lv_line }|.
    ENDIF.

  ENDMETHOD.

  METHOD error_get_attributes.

    " declared, NOT `DATA(lv_name) = CONV string( lr_attri->name )`: a CONV
    " that is the whole right-hand side of an assignment is "Redundant
    " conversion for type STRING" in SLIN - the assignment converts by
    " itself. The variable stays a string on purpose: the RTTI name is a
    " CHAR field whose trailing blanks have no business in the rendered name
    DATA lv_name TYPE string.

    FIELD-SYMBOLS <comp> TYPE any.
        DATA lt_attri TYPE abap_attrdescr_tab.
    DATA temp7 LIKE LINE OF lt_attri.
    DATA lr_attri LIKE REF TO temp7.
      DATA temp8 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.

    IF val IS NOT BOUND.
      RETURN.
    ENDIF.

    TRY.
        lt_attri = rtti_get_t_attri_by_oref( val ).
      CATCH cx_root.
        RETURN.
    ENDTRY.

    LOOP AT lt_attri REFERENCE INTO lr_attri      "#EC CI_SORTSEQ
         WHERE visibility  = cv_objectdescr_public
           AND is_constant = abap_false
           AND is_class    = abap_false.

      CASE lr_attri->name.
          " rendered by the caller (PREVIOUS as the next chain entry,
          " KERNEL_ERRID as its own line) or without information value
        WHEN `PREVIOUS` OR `TEXTID` OR `IS_RESUMABLE` OR `KERNEL_ERRID`.
          CONTINUE.
      ENDCASE.

      lv_name = lr_attri->name.
      " UNASSIGN + IS ASSIGNED, not sy-subrc - see unassign_data for the
      " release behaviour (#1937). INSIDE A LOOP the stale-subrc reading is
      " not just "skipped one attribute": a failed ASSIGN leaves the symbol
      " on the PREVIOUS iteration's attribute, so a stale 0 renders that
      " value under this attribute's name - a wrong value in the error dump,
      " which is the one place a reader has nothing else to go by
      UNASSIGN <comp>.
      ASSIGN val->(lv_name) TO <comp>.
      IF <comp> IS NOT ASSIGNED.
        CONTINUE.
      ENDIF.
      IF rtti_check_printable( <comp> ) = abap_false OR <comp> IS INITIAL.
        CONTINUE.
      ENDIF.

      CLEAR temp8.
      temp8-n = lv_name.
      temp8-v = c_trim( |{ <comp> }| ).
      INSERT temp8 INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD ui5_get_msg_type.

    " A (abort) and X (exit) are the two SAP message types above E - a
    " BAPIRET2 or SYMSG row of either is an error, never an information.
    " Upper-cased and trimmed as msg_get_type_rank does: a lower case `e`
    " was an information
    DATA temp9 TYPE string.
    DATA temp1 TYPE string.
    temp9 = val.
    temp1 = to_upper( c_trim( temp9 ) ).
    CASE temp1.
      WHEN `E` OR `A` OR `X`.
        result = cs_ui5_msg_type-e.
      WHEN `S`.
        result = cs_ui5_msg_type-s.
      WHEN `W`.
        result = cs_ui5_msg_type-w.
      WHEN OTHERS.
        result = cs_ui5_msg_type-i.
    ENDCASE.

  ENDMETHOD.

  METHOD rtti_check_typekind_number.

    CASE val.
      WHEN cl_abap_typedescr=>typekind_int
          OR cl_abap_typedescr=>typekind_int1
          OR cl_abap_typedescr=>typekind_int2
          OR cl_abap_typedescr=>typekind_packed
          OR cl_abap_typedescr=>typekind_float
          OR cl_abap_typedescr=>typekind_decfloat16
          OR cl_abap_typedescr=>typekind_decfloat34
          OR `8`.
        result = abap_true.
    ENDCASE.

  ENDMETHOD.

  METHOD time_add_seconds.
        DATA lx_root TYPE REF TO cx_root.

    TRY.
        result = cl_abap_tstmp=>add( tstmp = time
                                     secs  = seconds ).
      CATCH cx_root INTO lx_root.
        " what the class raises for a time stamp that is none
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            previous = lx_root.
    ENDTRY.

  ENDMETHOD.

  METHOD conv_string_to_date.

    DATA lt_val_groups TYPE string_table.
    DATA lt_fmt_groups TYPE string_table.
    DATA lv_group      TYPE string.
    DATA lv_index      TYPE i.

    DATA temp10 TYPE string.
    DATA lv_val LIKE temp10.
    DATA temp11 TYPE string.
    DATA lv_fmt LIKE temp11.
    DATA lv_clean TYPE string.
    DATA lv_i TYPE i.
      DATA lv_c TYPE string.
    DATA lv_fmt_clean TYPE string.
    DATA lv_year TYPE string.
    DATA lv_month TYPE string.
    DATA lv_day TYPE string.
      DATA temp12 LIKE LINE OF lt_fmt_groups.
      DATA lr_fmt LIKE REF TO temp12.
        FIELD-SYMBOLS <temp13> LIKE LINE OF lt_val_groups.
        DATA temp14 LIKE sy-tabix.
        DATA lv_len TYPE i.
        DATA lv_len_max LIKE lv_len.
      DATA lv_pos TYPE i.
    temp10 = val.
    lv_val = temp10.
    temp11 = format.
    lv_fmt = temp11.

    " the digits of the value, all of them and in their runs
    lv_clean = ``.
    lv_i = 0.
    WHILE lv_i < strlen( lv_val ).
      lv_c = lv_val+lv_i(1).
      IF lv_c >= `0` AND lv_c <= `9`.
        lv_clean = lv_clean && lv_c.
        lv_group = lv_group && lv_c.
      ELSEIF lv_group IS NOT INITIAL.
        INSERT lv_group INTO TABLE lt_val_groups.
        CLEAR lv_group.
      ENDIF.
      lv_i = lv_i + 1.
    ENDWHILE.
    IF lv_group IS NOT INITIAL.
      INSERT lv_group INTO TABLE lt_val_groups.
      CLEAR lv_group.
    ENDIF.

    " the letters of the format, all of them and in runs of one letter
    lv_fmt_clean = ``.
    lv_i = 0.
    WHILE lv_i < strlen( lv_fmt ).
      lv_c = lv_fmt+lv_i(1).
      IF lv_c = `Y` OR lv_c = `M` OR lv_c = `D`.
        lv_fmt_clean = lv_fmt_clean && lv_c.
        IF lv_group IS NOT INITIAL AND lv_group(1) <> lv_c.
          INSERT lv_group INTO TABLE lt_fmt_groups.
          CLEAR lv_group.
        ENDIF.
        lv_group = lv_group && lv_c.
      ELSEIF lv_group IS NOT INITIAL.
        INSERT lv_group INTO TABLE lt_fmt_groups.
        CLEAR lv_group.
      ENDIF.
      lv_i = lv_i + 1.
    ENDWHILE.
    IF lv_group IS NOT INITIAL.
      INSERT lv_group INTO TABLE lt_fmt_groups.
    ENDIF.

    lv_year  = ``.
    lv_month = ``.
    lv_day   = ``.

    " a value written with separators is read by its parts, in the order
    " the format names them: `5.3.2024` is the 5th of March, and a time
    " behind the date (`5.3.2024 10:30`) is left out. Read digit by digit,
    " the first value came out as an initial date and the second as the
    " year 2410. A day or a month may have one digit, a year its full
    " length; a part longer than the format allows is no date
    IF lines( lt_val_groups ) > 1 AND lines( lt_val_groups ) >= lines( lt_fmt_groups ).
      LOOP AT lt_fmt_groups REFERENCE INTO lr_fmt.
        lv_index = lv_index + 1.
        temp14 = sy-tabix.
        READ TABLE lt_val_groups INDEX lv_index ASSIGNING <temp13>.
        sy-tabix = temp14.
        IF sy-subrc <> 0.
          ASSERT 1 = 0.
        ENDIF.
        lv_group = <temp13>.
        lv_len = strlen( lr_fmt->* ).
        " one letter for the day or the month (`D.M.YYYY`, `M/D/YYYY`) is
        " the format without leading zeros: its part has one or two digits,
        " else the 15th and the months from October on were no date
        lv_len_max = lv_len.
        IF lr_fmt->*(1) <> `Y` AND lv_len_max < 2.
          lv_len_max = 2.
        ENDIF.
        IF strlen( lv_group ) > lv_len_max OR ( lr_fmt->*(1) = `Y` AND strlen( lv_group ) < lv_len ).
          RETURN.
        ENDIF.
        WHILE strlen( lv_group ) < lv_len.
          lv_group = `0` && lv_group.
        ENDWHILE.
        " a letter the format names twice (`DD.MM.YYYY HH:MM`) counts once
        CASE lr_fmt->*(1).
          WHEN `Y`.
            IF lv_year IS INITIAL.
              lv_year = lv_group.
            ENDIF.
          WHEN `M`.
            IF lv_month IS INITIAL.
              lv_month = lv_group.
            ENDIF.
          WHEN `D`.
            IF lv_day IS INITIAL.
              lv_day = lv_group.
            ENDIF.
        ENDCASE.
      ENDLOOP.
    ELSE.

      " fewer digits than the format asks for: no date, instead of reading
      " behind the end of the value
      IF strlen( lv_clean ) < strlen( lv_fmt_clean ).
        RETURN.
      ENDIF.

      lv_pos = 0.
      lv_i = 0.
      WHILE lv_i < strlen( lv_fmt_clean ).
        lv_c = lv_fmt_clean+lv_i(1).
        CASE lv_c.
          WHEN `Y`.
            lv_year = lv_year && lv_clean+lv_pos(1).
          WHEN `M`.
            lv_month = lv_month && lv_clean+lv_pos(1).
          WHEN `D`.
            lv_day = lv_day && lv_clean+lv_pos(1).
        ENDCASE.
        lv_pos = lv_pos + 1.
        lv_i = lv_i + 1.
      ENDWHILE.

    ENDIF.

    " the date field is year, month and day at fixed places: a month or a
    " day of one digit (format `D.M.YYYY`) gets its zero, and a format
    " without all three, or with a year of two digits, gives no date -
    " joined as read, `5.3.2024` came out as the field `202435  `
    IF strlen( lv_month ) = 1.
      lv_month = `0` && lv_month.
    ENDIF.
    IF strlen( lv_day ) = 1.
      lv_day = `0` && lv_day.
    ENDIF.
    IF strlen( lv_year ) <> 4 OR strlen( lv_month ) <> 2 OR strlen( lv_day ) <> 2.
      RETURN.
    ENDIF.

    result = lv_year && lv_month && lv_day.

  ENDMETHOD.

  METHOD ui5_msg_box_format.

    DATA lt_msg TYPE zabapdoc_cl_adoc_docx_context=>ty_t_msg.
    DATA lv_lines TYPE i.
    DATA lv_type TYPE string.
    DATA lv_rank TYPE i.
    DATA temp15 LIKE LINE OF lt_msg.
    DATA lr_type LIKE REF TO temp15.
      DATA lv_type_row TYPE string.
      DATA temp16 TYPE i.
      DATA lv_rank_row LIKE temp16.
      FIELD-SYMBOLS <temp17> LIKE LINE OF lt_msg.
      DATA temp18 LIKE sy-tabix.
    DATA lt_detail_items TYPE string_table.
    DATA temp19 LIKE LINE OF lt_msg.
    DATA lr_msg LIKE REF TO temp19.
      DATA temp20 LIKE LINE OF lt_detail_items.
    lt_msg = msg_get_t( val ).

    " a structure that carries none of the message components maps to an
    " entry with no text at all - that is not a message, it is data, and it
    " used to reach the box as a popup with a blank line in it. Dropping it
    " here is what lets `skip` mean "nothing in here is a message" and lets
    " the caller fall back to ui5_data_box_format( )
    DELETE lt_msg WHERE text IS INITIAL.

    lv_lines = lines( lt_msg ).

    IF lv_lines = 0.
      result-skip = abap_true.
      RETURN.
    ENDIF.

    " the box takes its type/title from the MOST SEVERE message, also when
    " several are collapsed into one box below: a warning followed by an
    " error is an error box (it took the first message's type until
    " 2026-10, which opened [W, E] as a warning). Error over warning over
    " success and information, which rank the same - the first of them wins
    lv_type = ``.
    lv_rank = -1.
    LOOP AT lt_msg REFERENCE INTO lr_type.
      lv_type_row = ui5_get_msg_type( lr_type->type ).
      IF lv_type_row = cs_ui5_msg_type-e.
        temp16 = 2.
      ELSEIF lv_type_row = cs_ui5_msg_type-w.
        temp16 = 1.
      ELSE.
        temp16 = 0.
      ENDIF.
      lv_rank_row = temp16.
      IF lv_rank_row > lv_rank.
        lv_rank = lv_rank_row.
        lv_type = lv_type_row.
      ENDIF.
    ENDLOOP.
    result-title = lv_type.
    result-type  = to_lower( lv_type ).

    IF lv_lines = 1.
      temp18 = sy-tabix.
      READ TABLE lt_msg INDEX 1 ASSIGNING <temp17>.
      sy-tabix = temp18.
      IF sy-subrc <> 0.
        ASSERT 1 = 0.
      ENDIF.
      result-text = <temp17>-text.
      RETURN.
    ENDIF.

    " several messages: a counting headline plus every text as a bullet. No
    " blank around it - the box shows the text as written, and the template
    " used to carry one on either side
    result-text = |{ lv_lines } Messages found:|.
    " the texts are data inside markup, escaped like every sibling renderer
    " escapes its values: unescaped, `Enter a value for <MATNR>` lost its
    " token to the frontend sanitizer, which drops an unknown element
    LOOP AT lt_msg REFERENCE INTO lr_msg.
      temp20 = |<li>{ c_escape_html( lr_msg->text ) }</li>|.
      INSERT temp20 INTO TABLE lt_detail_items.
    ENDLOOP.
    result-details = html_get_list( lt_detail_items ).

  ENDMETHOD.

  METHOD ui5_data_box_format.

    " a character value is its own text, whatever is in it - an empty one
    " included, which is the shape message_box_display( lv_text ) has always
    " had and is not this method's to change
    IF rtti_check_clike( val ) = abap_true.
      IF html_check( val ) = abap_true.
        " markup in the box text would be shown as the tags it is written
        " with - a message box renders its text as plain text and its
        " DETAILS as formatted text, so that is where HTML belongs. The
        " plain text behind it stays as the headline
        result-text    = html_get_plain( val ).
        result-details = val.
      ELSE.
        result-text = val.
      ENDIF.
      RETURN.
    ENDIF.

    " a number, a date, a hex value: shown the way the runtime writes it
    IF rtti_check_printable( val ) = abap_true.
      result-text = data_get_string( val ).
      RETURN.
    ENDIF.

    " complex data that is initial stays silent. A caller that hands over
    " the result table of a call it just made expects no box when the call
    " returned nothing
    IF val IS INITIAL.
      result-skip = abap_true.
      RETURN.
    ENDIF.

    result-text    = data_get_headline( val ).
    result-details = data_render( val   = val
                                  depth = 0 ).

    IF result-text IS INITIAL AND result-details IS INITIAL.
      result-skip = abap_true.
    ENDIF.

  ENDMETHOD.

  METHOD data_render.

    " the recursion stops here rather than in every branch below, and says
    " in the output that it did
    IF depth > cv_data_max_depth.
      result = `<em>...</em>`.
      RETURN.
    ENDIF.

    CASE rtti_get_type_kind( val ).
      WHEN cl_abap_datadescr=>typekind_table.
        result = data_render_tab( val   = val
                                  depth = depth ).
      WHEN cl_abap_datadescr=>typekind_struct1 OR cl_abap_datadescr=>typekind_struct2.
        result = data_render_struc( val   = val
                                    depth = depth ).
      WHEN cl_abap_datadescr=>typekind_oref.
        result = data_render_oref( val   = val
                                   depth = depth ).
      WHEN cl_abap_datadescr=>typekind_dref.
        result = data_render_dref( val   = val
                                   depth = depth ).
      WHEN OTHERS.
        result = c_escape_html( data_get_string( val ) ).
    ENDCASE.

  ENDMETHOD.

  METHOD data_render_tab.

    DATA lt_item TYPE string_table.
    DATA lv_no   TYPE i.

    FIELD-SYMBOLS <tab> TYPE ANY TABLE.
    FIELD-SYMBOLS <row> TYPE ANY.
        DATA temp21 LIKE LINE OF lt_item.
      DATA temp22 LIKE LINE OF lt_item.

    " IS ASSIGNED, not sy-subrc - the unassign_data rule: on some releases a
    " successful ASSIGN leaves sy-subrc as it was, and the caller chain
    " (box_resolve -> ui5_msg_box_format's DELETE ... WHERE with no hit ->
    " here) arrives with a stale 4, which rendered "Table with N entries"
    " over an empty body. The symbol is declared fresh and assigned once
    ASSIGN val TO <tab>.
    IF <tab> IS NOT ASSIGNED.
      RETURN.
    ENDIF.

    LOOP AT <tab> ASSIGNING <row>.
      lv_no = lv_no + 1.
      IF lv_no > cv_data_max_rows.
        temp21 = |<li><em>... { lines( <tab> ) - cv_data_max_rows } more entries</em></li>|.
        INSERT temp21
               INTO TABLE lt_item.
        EXIT.
      ENDIF.
      temp22 = |<li>{ data_render( val = <row>
depth = depth + 1 ) }</li>|.
      INSERT temp22 INTO TABLE lt_item.
    ENDLOOP.

    result = html_get_list( items   = lt_item
                            ordered = abap_true ).

  ENDMETHOD.

  METHOD data_render_struc.

    DATA lt_item TYPE string_table.
    " declared, not CONV string( ) - see error_get_attributes
    DATA lv_name TYPE string.

    FIELD-SYMBOLS <comp> TYPE any.
        DATA lt_attri TYPE abap_component_tab.
    DATA temp23 LIKE LINE OF lt_attri.
    DATA lr_attri LIKE REF TO temp23.

    TRY.
        lt_attri = rtti_get_t_attri_by_any( val ).
      CATCH cx_root.
        " a structure RTTI cannot describe still has a value - the caller
        " keeps the headline, the details stay empty
        RETURN.
    ENDTRY.

    LOOP AT lt_attri REFERENCE INTO lr_attri.
      lv_name = lr_attri->name.
      ASSIGN COMPONENT lv_name OF STRUCTURE val TO <comp>.
      IF sy-subrc <> 0.
        CONTINUE.
      ENDIF.
      INSERT data_render_item( name  = lv_name
                               val   = <comp>
                               depth = depth ) INTO TABLE lt_item.
    ENDLOOP.

    result = html_get_list( lt_item ).

  ENDMETHOD.

  METHOD data_render_oref.

    DATA lo_obj  TYPE REF TO object.
    DATA lt_item TYPE string_table.
    " declared, not CONV string( ) - see error_get_attributes
    DATA lv_name TYPE string.

    FIELD-SYMBOLS <comp> TYPE any.
        DATA lt_attri TYPE abap_attrdescr_tab.
    DATA temp24 LIKE LINE OF lt_attri.
    DATA lr_attri LIKE REF TO temp24.

    TRY.
        lo_obj = val.
      CATCH cx_root.
        RETURN.
    ENDTRY.
    IF lo_obj IS NOT BOUND.
      RETURN.
    ENDIF.

    " an exception carries its own text, and that text is the whole story -
    " its attributes are the placeholders that are already substituted in it
    result = data_get_exc_text( lo_obj ).
    IF result IS NOT INITIAL.
      result = c_escape_html( result ).
      RETURN.
    ENDIF.

    TRY.
        lt_attri = rtti_get_t_attri_by_oref( lo_obj ).
      CATCH cx_root.
        RETURN.
    ENDTRY.

    " the public state is what an object can show of itself; a constant is
    " the type's, not this instance's, and a class attribute is nobody's
    LOOP AT lt_attri REFERENCE INTO lr_attri      "#EC CI_SORTSEQ
         WHERE visibility  = cv_objectdescr_public
           AND is_constant = abap_false
           AND is_class    = abap_false.
      lv_name = lr_attri->name.
      " UNASSIGN + IS ASSIGNED, not sy-subrc - the loop-carried case, see
      " error_get_attributes for why the difference matters here
      UNASSIGN <comp>.
      ASSIGN lo_obj->(lv_name) TO <comp>.
      IF <comp> IS NOT ASSIGNED.
        CONTINUE.
      ENDIF.
      INSERT data_render_item( name  = lv_name
                               val   = <comp>
                               depth = depth ) INTO TABLE lt_item.
    ENDLOOP.

    result = html_get_list( lt_item ).

  ENDMETHOD.

  METHOD data_render_dref.

    DATA lr_data TYPE REF TO data.

    FIELD-SYMBOLS <val> TYPE any.

    TRY.
        lr_data = val.
      CATCH cx_root.
        RETURN.
    ENDTRY.
    IF lr_data IS NOT BOUND.
      RETURN.
    ENDIF.

    " IS ASSIGNED, not sy-subrc - see data_render_tab and unassign_data
    ASSIGN lr_data->* TO <val>.
    IF <val> IS NOT ASSIGNED.
      RETURN.
    ENDIF.

    " a reference is no level of its own for the reader, but it is one for
    " the recursion: a structure that points at itself would otherwise
    " never reach the depth limit
    result = data_render( val   = <val>
                          depth = depth + 1 ).

  ENDMETHOD.

  METHOD data_render_item.

    DATA lv_val TYPE string.
    lv_val = data_render( val   = val
                                depth = depth + 1 ).

    result = |<li><strong>{ c_escape_html( name ) }</strong>: { lv_val }</li>|.

  ENDMETHOD.

  METHOD data_get_headline.

    FIELD-SYMBOLS <tab> TYPE ANY TABLE.
        DATA lv_lines TYPE i.
            DATA lt_attri TYPE abap_component_tab.
        DATA lo_obj TYPE REF TO object.

    CASE rtti_get_type_kind( val ).

      WHEN cl_abap_datadescr=>typekind_table.
        " guarded like data_render_tab, and for the same caller chain: a
        " table the ASSIGN cannot take leaves the symbol unassigned, and
        " lines( ) on it is a GETWA_NOT_ASSIGNED dump - the headline of a
        " message box is no reason to end a request. No headline then; the
        " box falls back the way it does for an undescribable structure
        ASSIGN val TO <tab>.
        IF <tab> IS NOT ASSIGNED.
          RETURN.
        ENDIF.
        lv_lines = lines( <tab> ).
        IF lv_lines = 1.
          result = `Table with 1 entry`.
        ELSE.
          result = |Table with { lv_lines } entries|.
        ENDIF.

      WHEN cl_abap_datadescr=>typekind_struct1 OR cl_abap_datadescr=>typekind_struct2.
        TRY.
            lt_attri = rtti_get_t_attri_by_any( val ).
            result = |Structure with { lines( lt_attri ) } fields|.
          CATCH cx_root.
            result = `Structure`.
        ENDTRY.

      WHEN cl_abap_datadescr=>typekind_oref.
        TRY.
            lo_obj = val.
            result = |Object { rtti_get_classname_by_ref( lo_obj ) }|.
          CATCH cx_root.
            result = `Object`.
        ENDTRY.

      WHEN OTHERS.
        result = `Data`.

    ENDCASE.

  ENDMETHOD.

  METHOD data_get_string.

    " the plain assignment is what turns an elementary value into its text
    " - the same trick get_comp_str( ) uses. A value the runtime refuses to
    " convert must not be the reason a box does not appear
    TRY.
        " a number through a string template: the assignment puts the sign
        " BEHIND it - -5 came out as `5-`, a packed -12.50 as `12.50-`
        IF rtti_check_typekind_number( rtti_get_type_kind( val ) ) = abap_true.
          result = |{ val }|.
        ELSE.
          result = val.
        ENDIF.
      CATCH cx_root ##NO_HANDLER.
    ENDTRY.

    " a number reaches a character target right-aligned in the length its
    " type needs (` 12` for an i on some runtimes), and a CHAR field brings
    " its padding along - neither is what the value says
    result = c_trim( result ).

  ENDMETHOD.

  METHOD data_get_exc_text.
        DATA temp25 TYPE REF TO cx_root.

    TRY.
        temp25 ?= val.
        result = temp25->get_text( ).
      CATCH cx_root ##NO_HANDLER.
        " not an exception, or one that cannot render itself
    ENDTRY.

  ENDMETHOD.

  METHOD html_get_list.

    IF items IS INITIAL.
      RETURN.
    ENDIF.

    IF ordered = abap_true.
      result = |<ol>{ concat_lines_of( items ) }</ol>|.
    ELSE.
      result = |<ul>{ concat_lines_of( items ) }</ul>|.
    ENDIF.

  ENDMETHOD.

  METHOD html_check.

    " a closing tag is the one shape a business text does not produce by
    " accident; the void elements are the ones that have none. CS ignores
    " case, so `</DIV>` and `<BR/>` are covered with it
    DATA temp2 TYPE xsdboolean.
    temp2 = boolc( val CS `</`
OR val CS `<br`
OR val CS `<hr`
OR val CS `<img` ).
    result = temp2.

  ENDMETHOD.

  METHOD html_get_plain.
    DATA lv_open TYPE i.

    " one pass over the text: every tag becomes a blank (so that
    " `<td>a</td><td>b</td>` does not read as `ab`), and an unclosed tag
    " takes the rest of the text with it. The loop this used to be re-sliced
    " the remainder once per tag - quadratic over a long body, in the path
    " that renders an HTML message for the box. A tag starts with a letter,
    " `/` or `!` after its `<` and holds no other `<`: a `<` of the text
    " (`1 < 2<br>3`) ran to the `>` of the next tag and took the text
    " between with it, and the cut below took everything after it
    result = val.
    result = replace( val   = result
                      regex = `<[a-zA-Z/!][^<>]*>`
                      with  = ` `
                      occ   = 0 ) ##REGEX_POSIX.
    lv_open = find( val   = result
                          regex = `<[a-zA-Z/!][^>]*$` ) ##REGEX_POSIX.
    IF lv_open >= 0.
      result = |{ substring( val = result
                             len = lv_open ) } |.
    ENDIF.

    " the entities the stripped text would otherwise show as written
    result = replace( val = result sub = `&nbsp;` with = ` ` occ = 0 ).
    result = replace( val = result sub = `&lt;` with = `<` occ = 0 ).
    result = replace( val = result sub = `&gt;` with = `>` occ = 0 ).
    result = replace( val = result sub = `&amp;` with = `&` occ = 0 ).
    result = condense( result ).

    IF strlen( result ) > cv_data_max_text.
      result = |{ substring( val = result
                             len = cv_data_max_text ) }...|.
    ENDIF.

  ENDMETHOD.

  METHOD rtti_check_wide_number.
        DATA temp3 TYPE xsdboolean.

    CASE val->type_kind.
      WHEN cl_abap_typedescr=>typekind_packed.
        " 2n - 1 digits in n bytes: 8 bytes hold 15, 9 bytes 17. A
        " timestamp is wide by length and travels as ISO text - by name, as
        " ajson tells it apart
        temp3 = boolc( val->length > 8
AND val->absolute_name <> `\TYPE=TIMESTAMPL` ).
        result = temp3.
      WHEN cl_abap_typedescr=>typekind_decfloat16 OR cl_abap_typedescr=>typekind_decfloat34 OR `8`.
        " `8`: typekind_int8, a constant lower releases do not have
        result = abap_true.
    ENDCASE.

  ENDMETHOD.

  " ========== String Extras ==========

  " ========== Number Formatting ==========

  " ========== i18n / Text Resolution ==========

  " ========== Itab Extras ==========

  " ========== Validation Helpers ==========

  METHOD check_is_date_valid.
    DATA lv_date  TYPE d.
    DATA lv_str   TYPE string.
    DATA lv_year  TYPE i.
    DATA lv_month TYPE i.
    DATA lv_day   TYPE i.
    DATA lv_max   TYPE i.
    DATA lv_fmt   TYPE string.

    " digits written in one run are the date and nothing else: one digit
    " more than the format has letters (`202403151` for YYYYMMDD) is no
    " date. conv_string_to_date reads the first eight and drops the rest,
    " as it does with a time behind a date
    DATA temp26 TYPE string.
    DATA temp4 TYPE xsdboolean.
    temp26 = val.
    lv_str = condense( temp26 ).
    IF lv_str IS NOT INITIAL AND lv_str CO `0123456789`.
      lv_fmt = format.
      lv_max = count( val = lv_fmt
                      sub = `Y` )
             + count( val = lv_fmt
                      sub = `M` )
             + count( val = lv_fmt
                      sub = `D` ).
      IF strlen( lv_str ) > lv_max.
        RETURN.
      ENDIF.
    ENDIF.

    TRY.
        lv_date = conv_string_to_date( val    = val
                                       format = format ).
      CATCH cx_root.
        RETURN.
    ENDTRY.

    " a date field takes any eight characters - `20240230` is as welcome as
    " `20240229`, nothing checks the calendar on assignment. So the month
    " and the day are checked here
    lv_str = lv_date.
    IF strlen( lv_str ) <> 8 OR lv_str CN `0123456789`.
      RETURN.
    ENDIF.
    lv_year  = lv_str(4).
    lv_month = lv_str+4(2).
    lv_day   = lv_str+6(2).
    IF lv_year < 1 OR lv_month < 1 OR lv_month > 12 OR lv_day < 1.
      RETURN.
    ENDIF.

    CASE lv_month.
      WHEN 4 OR 6 OR 9 OR 11.
        lv_max = 30.
      WHEN 2.
        IF ( lv_year MOD 4 = 0 AND lv_year MOD 100 <> 0 ) OR lv_year MOD 400 = 0.
          lv_max = 29.
        ELSE.
          lv_max = 28.
        ENDIF.
      WHEN OTHERS.
        lv_max = 31.
    ENDCASE.

    temp4 = boolc( lv_day <= lv_max ).
    result = temp4.
  ENDMETHOD.

  " ========== Deep Comparison ==========

  " ========== Stopwatch ==========

  " ========== Authorization Check ==========

  " ========== Enum/Domain Helpers ==========

  " ========== Deep Field Access ==========

  " ========== BAL Extensions ==========

  " ========== Transport Extensions ==========

  " ========== Lock Extensions ==========

  " ========== Number Range ==========

  " ========== Change Documents ==========

  " ========== Background Job ==========

  " ========== Email ==========

  METHOD check_abap_cloud.

    IF gv_check_cloud_cached = abap_true.
      result = gv_check_cloud.
      RETURN.
    ENDIF.

    TRY.
        cl_abap_typedescr=>describe_by_name( `T100` ).
        gv_check_cloud = abap_false.
      CATCH cx_root.
        gv_check_cloud = abap_true.
    ENDTRY.
    gv_check_cloud_cached = abap_true.
    result = gv_check_cloud.

  ENDMETHOD.

  METHOD sy_get.

    result-datum = sy-datum.
    result-uzeit = sy-uzeit.
    result-uname = sy-uname.
    result-sysid = sy-sysid.
    result-saprl = sy-saprl.

  ENDMETHOD.

  METHOD conv_decode_x_base64.
    DATA lv_web_http_name TYPE c LENGTH 19.
    DATA classname        TYPE c LENGTH 15.

    " the line breaks and blanks of a wrapped encoding are no characters of it
    DATA lv_val TYPE string.
    lv_val = replace( val  = replace( val  = replace( val  = val
                                                             sub  = |\n|
                                                             with = ``
                                                             occ  = 0 )
                                             sub  = |\r|
                                             with = ``
                                             occ  = 0 )
                            sub  = ` `
                            with = ``
                            occ  = 0 ).

    TRY.

        lv_web_http_name = `CL_WEB_HTTP_UTILITY`.
        CALL METHOD (lv_web_http_name)=>(`DECODE_X_BASE64`)
          EXPORTING
            encoded = lv_val
          RECEIVING
            decoded = result.
        RETURN.

      CATCH cx_root ##NO_HANDLER.
        " not there - the classic class below
    ENDTRY.

    TRY.

        classname = `CL_HTTP_UTILITY`.
        CALL METHOD (classname)=>(`DECODE_X_BASE64`)
          EXPORTING
            encoded = lv_val
          RECEIVING
            decoded = result.
        RETURN.
      CATCH cx_root ##NO_HANDLER.
        " neither (the transpiled runtime) - plain ABAP below
    ENDTRY.

    result = conv_decode_x_base64_abap( lv_val ).

  ENDMETHOD.

  METHOD conv_get_string_by_xstring.

    DATA lv_invalid TYPE abap_bool.

    " UTF-8 through the code-page method: one implementation of the two
    " conversion APIs and their fallback, not two
    conv_get_string_by_xstring_cp( EXPORTING val      = val
                                             codepage = `UTF-8`
                                             encoding = `UTF-8`
                                   IMPORTING result   = result
                                             invalid  = lv_invalid ).
    IF lv_invalid = abap_true.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `INVALID_UTF8 - the bytes are no valid UTF-8`.
    ENDIF.

  ENDMETHOD.

  METHOD conv_get_xstring_by_string.

    DATA conv           TYPE REF TO object.
    DATA conv_codepage  TYPE c LENGTH 21.
    DATA conv_out_class TYPE c LENGTH 19.
    DATA lx_first       TYPE REF TO cx_root.

    TRY.

        conv_codepage = `CL_ABAP_CONV_CODEPAGE`.
        CALL METHOD (conv_codepage)=>create_out
          RECEIVING
            instance = conv.

        CALL METHOD conv->(`IF_ABAP_CONV_OUT~CONVERT`)
          EXPORTING
            source = val
          RECEIVING
            result = result.
        RETURN.

      CATCH cx_root INTO lx_first ##NO_HANDLER.
        " deliberate, same as conv_get_string_by_xstring: the capture is the
        " handling, the fall-through is the point
    ENDTRY.

    " Guarded for the same reason as its counterpart above: an unguarded
    " fallback let a raw dynamic-call exception out of a utility method.
    TRY.

        conv_out_class = `CL_ABAP_CONV_OUT_CE`.
        CALL METHOD (conv_out_class)=>create
          EXPORTING
            encoding = `UTF-8`
          RECEIVING
            conv     = conv.

        CALL METHOD conv->(`CONVERT`)
          EXPORTING
            data   = val
          IMPORTING
            buffer = result.

      CATCH cx_root.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = |UNSUPPORTED_CODEPAGE_API - neither CL_ABAP_CONV_CODEPAGE | &&
                       |nor CL_ABAP_CONV_OUT_CE could convert here|
            previous = lx_first.
    ENDTRY.

  ENDMETHOD.

  METHOD uuid_get_c32.
    DATA lv_uuid      TYPE c LENGTH 32.
    DATA lv_classname TYPE string.
    DATA lv_fm        TYPE string.
        DATA lx_uuid TYPE REF TO cx_root.

    TRY.

        TRY.

            lv_classname = `CL_SYSTEM_UUID`.
            CALL METHOD (lv_classname)=>if_system_uuid_static~create_uuid_c32
              RECEIVING
                uuid = lv_uuid.

          CATCH cx_root.

            lv_fm = `GUID_CREATE`.
            " error_message: a message the module sends would otherwise end
            " the request, which no CATCH reaches
            CALL FUNCTION lv_fm
              IMPORTING
                ev_guid_32    = lv_uuid
              EXCEPTIONS
                error_message = 1
                OTHERS        = 2.
            IF sy-subrc <> 0.
              RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
                EXPORTING
                  val = `GUID_CREATE_FAILED`.
            ENDIF.

        ENDTRY.

        result = lv_uuid.

      CATCH cx_root INTO lx_uuid.
        " both UUID mechanisms failed - raise the framework exception so the
        " consumer's single top-level catch can turn it into a handled error.
        " ASSERT would raise the uncatchable ASSERTION_FAILED and bypass that
        " catch (short dump instead of a handled error response).
        " zabapdoc_cx_adoc_docx_error reads a uuid when it renders its full report,
        " so a renderer running while the raise below is on its way would
        " re-enter this method. gv_uuid_failed makes that nested call return an
        " empty UUID instead of raising again.
        IF gv_uuid_failed = abap_true.
          RETURN.
        ENDIF.
        gv_uuid_failed = abap_true.
        TRY.
            RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
              EXPORTING
                val = lx_uuid.
          CLEANUP.
            CLEAR gv_uuid_failed.
        ENDTRY.
    ENDTRY.
  ENDMETHOD.

  METHOD msg_get_type_rank.

    DATA temp27 TYPE string.
    DATA temp1 TYPE string.
    temp27 = val.
    temp1 = to_upper( c_trim( temp27 ) ).
    CASE temp1.
      WHEN `E` OR `A` OR `X`.
        result = 4.
      WHEN `W`.
        result = 3.
      WHEN `S`.
        result = 2.
      WHEN `I`.
        result = 1.
      WHEN OTHERS.
        result = 0.
    ENDCASE.

  ENDMETHOD.

  METHOD msg_get_internal.
        FIELD-SYMBOLS <tab> TYPE ANY TABLE.
        DATA lt_attri TYPE abap_component_tab.
        DATA temp28 TYPE ty_s_msg.
        DATA ls_result LIKE temp28.
        DATA temp29 LIKE LINE OF lt_attri.
        DATA ls_attri LIKE REF TO temp29.
          FIELD-SYMBOLS <comp> TYPE any.
          DATA temp30 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_msg.

    CASE rtti_get_type_kind( val ).

      WHEN cl_abap_datadescr=>typekind_table.
        " guarded like data_render_tab and data_get_headline - handing an
        " UNASSIGNED symbol to the method below is a GETWA_NOT_ASSIGNED
        " dump. No messages then, which is what "nothing in here is a
        " message" means to the caller: it falls back to the data renderer
        ASSIGN val TO <tab>.
        IF <tab> IS NOT ASSIGNED.
          RETURN.
        ENDIF.
        result = msg_get_internal_tab( <tab> ).

      WHEN cl_abap_datadescr=>typekind_struct1 OR cl_abap_datadescr=>typekind_struct2.

        IF val IS INITIAL.
          RETURN.
        ENDIF.

        IF iv_check_rap = abap_true AND check_is_rap_struct( val ) = abap_true.
          result = msg_get_rap( val ).
          RETURN.
        ENDIF.

        lt_attri = rtti_get_t_attri_by_any( val ).

        CLEAR temp28.
        ls_result = temp28.
        LOOP AT lt_attri REFERENCE INTO ls_attri.
          ASSIGN COMPONENT ls_attri->name OF STRUCTURE val TO <comp>.
          IF sy-subrc <> 0.
            CONTINUE.
          ENDIF.

          " only an ITEM that can HOLD messages is the envelope's payload -
          " a table, a structure or an object (the BALI item). A plain
          " ITEM field (a position number) became the whole message and
          " dropped the structure's other fields
          IF ls_attri->name = `ITEM` AND check_msg_container( <comp> ) = abap_true.
            result = msg_get_internal( <comp> ).
            RETURN.
          ENDIF.
          ls_result = msg_map( name = ls_attri->name
                               val  = <comp>
                               msg  = ls_result ).

        ENDLOOP.
        " a T100 message is a class AND a number. A component called ID
        " alone is the key column of any business row - built into a
        " message, it gave `I:0001:` (a missing class still answers a text)
        " and the data never reached the data renderer it was meant for
        IF ls_result-text IS INITIAL AND ls_result-id IS NOT INITIAL AND ls_result-no IS NOT INITIAL.
          ls_result-id = to_upper( ls_result-id ).
          MESSAGE ID ls_result-id TYPE `I` NUMBER ls_result-no
                  WITH ls_result-v1 ls_result-v2 ls_result-v3 ls_result-v4
                  INTO ls_result-text.
        ENDIF.
        INSERT ls_result INTO TABLE result.

      WHEN cl_abap_datadescr=>typekind_oref.
        " an unbound reference carries no message - guarded like the struct
        " and table branches guard theirs. Unguarded it fell through the
        " three handlers of msg_get_by_oref into a describe on the null
        " reference, and message_box_display( unbound ) ended in a 500
        " instead of the documented silence
        IF val IS NOT INITIAL.
          result = msg_get_by_oref( val ).
        ENDIF.

      WHEN OTHERS.

        " skip an empty character value like the struct branch does -
        " otherwise msg_get_t's val2 fallback can never take over and the
        " caller renders a message box with blank text
        IF rtti_check_clike( val ) IS NOT INITIAL AND val IS NOT INITIAL.
          CLEAR temp30.
          temp30-text = val.
          INSERT temp30 INTO TABLE result.
        ENDIF.
    ENDCASE.

  ENDMETHOD.

  METHOD msg_get_by_oref.
        DATA temp31 TYPE REF TO cx_root.
        DATA lx LIKE temp31.
        DATA temp32 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_msg.
    DATA obj TYPE REF TO object.
    DATA lr_tab TYPE REF TO data.
    FIELD-SYMBOLS <tab> TYPE any.
    DATA temp33 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_msg.

    " four shapes, tried in turn and each on its own level - the nested
    " TRY/CATCH pyramid this used to be carried the attribute mapping twice,
    " three CATCH blocks deep, one fix away from drifting. Every attempt
    " that fails falls through to the next; the last one cannot fail
    " quietly, it maps whatever public attributes the object has

    " 1. an exception: its text, and its public attributes over it
    TRY.
        temp31 ?= val.
        lx = temp31.
        CLEAR temp32.
        temp32-type = `E`.
        temp32-text = lx->get_text( ).
        INSERT msg_get_by_oref_attri( io_obj = lx
                                      is_msg = temp32 ) INTO TABLE result.
        RETURN.
      CATCH cx_root ##NO_HANDLER.
    ENDTRY.

    obj = val.

    " 2. an application log (IF_BALI_LOG)
    TRY.
        CREATE DATA lr_tab TYPE (`if_bali_log=>ty_item_table`).
        ASSIGN lr_tab->* TO <tab>.
        CALL METHOD obj->(`IF_BALI_LOG~GET_ALL_ITEMS`)
          RECEIVING
            item_table = <tab>.
        INSERT LINES OF msg_get_internal( <tab> ) INTO TABLE result.
        RETURN.
      CATCH cx_root ##NO_HANDLER.
    ENDTRY.

    " 3. a logger (ZIF_LOGGER)
    TRY.
        CREATE DATA lr_tab TYPE (`BAPIRETTAB`).
        ASSIGN lr_tab->* TO <tab>.
        CALL METHOD obj->(`ZIF_LOGGER~EXPORT_TO_TABLE`)
          RECEIVING
            rt_bapiret = <tab>.
        INSERT LINES OF msg_get_internal( <tab> ) INTO TABLE result.
        RETURN.
      CATCH cx_root ##NO_HANDLER.
    ENDTRY.

    " 4. any object: whatever public attributes carry a message part
    CLEAR temp33.
    INSERT msg_get_by_oref_attri( io_obj = obj
                                  is_msg = temp33 ) INTO TABLE result.

  ENDMETHOD.

  METHOD msg_map.

    result = msg.

    " The value is a component of an ARBITRARY structure: msg_get_internal
    " walks whatever an app hands to message_box_display( ) and maps every
    " component BY NAME. A business structure with a component that happens
    " to be called TEXT, ID, TYPE or V1 and is a TABLE, a nested structure
    " or a reference is not a message part - and the assignments below are
    " no class-based exception for it, they are a MOVE type conflict
    " (OBJECTS_MOVE_NOT_SUPPORTED on a system, "table, no header line" in
    " the transpiled runtime). So the box that was supposed to REPORT a
    " problem was the crash: nothing between here and the app's own main( )
    " catches it, and the roundtrip ended as a 500.
    " Decided BEFORE anything is assigned, which is the same rule
    " z2ui5_cl_ui5_srv_model=>delta_apply_field follows for the same reason
    " - a runtime error cannot be caught after the fact. A skipped component
    " simply is not a message part: the entry ends up without a text,
    " ui5_msg_box_format drops it, and the caller falls back to the DATA
    " renderer, which shows the whole structure including that component
    IF rtti_check_printable( val ) = abap_false.
      RETURN.
    ENDIF.

    CASE name.
      WHEN `ID` OR `MSGID` OR `ARBGB`.
        result-id = val.
      WHEN `NO` OR `NUMBER` OR `MSGNO` OR `TXTNR`.
        result-no = val.
      WHEN `MESSAGE` OR `TEXT`.
        result-text = val.
      WHEN `TYPE` OR `MSGTY` OR `M_SEVERITY`.
        result-type = val.
      WHEN `MESSAGE_V1` OR `MSGV1` OR `V1`.
        result-v1 = val.
      WHEN `MESSAGE_V2` OR `MSGV2` OR `V2`.
        result-v2 = val.
      WHEN `MESSAGE_V3` OR `MSGV3` OR `V3`.
        result-v3 = val.
      WHEN `MESSAGE_V4` OR `MSGV4` OR `V4`.
        result-v4 = val.
      WHEN `TIME_STMP`.
        " the one target that is not a string: a printable but non-numeric
        " value (`2026-09-16 10:00` in a char field of that name) converts
        " into the packed timestamp with CX_SY_CONVERSION_NO_NUMBER, which
        " is catchable where the MOVE conflict above is not - caught, and
        " the entry keeps no timestamp rather than costing the whole box
        TRY.
            result-timestampl = val.
          CATCH cx_root ##NO_HANDLER.
        ENDTRY.
    ENDCASE.

  ENDMETHOD.

  METHOD check_is_rap_struct.

    DATA lt_attri TYPE abap_component_tab.
    DATA temp34 LIKE LINE OF lt_attri.
    DATA ls_attri LIKE REF TO temp34.
          DATA temp35 TYPE REF TO cl_abap_tabledescr.
          DATA lo_line TYPE REF TO cl_abap_datadescr.
          DATA temp36 TYPE REF TO cl_abap_structdescr.
          DATA lt_comps TYPE abap_component_tab.
          DATA temp37 LIKE LINE OF lt_comps.
          DATA ls_comp LIKE REF TO temp37.
    lt_attri = rtti_get_t_attri_by_any( val ).

    LOOP AT lt_attri REFERENCE INTO ls_attri.
      CASE ls_attri->name.
        WHEN `%MSG` OR `%FAIL` OR `%OTHER`.
          result = abap_true.
          RETURN.
      ENDCASE.
    ENDLOOP.

    LOOP AT lt_attri REFERENCE INTO ls_attri.
      " the component's descriptor is already in the attribute table - no
      " ASSIGN and no describe_by_data per component
      IF ls_attri->type->kind <> cl_abap_typedescr=>kind_table.
        CONTINUE.
      ENDIF.

      TRY.
          temp35 ?= ls_attri->type.
          lo_line = temp35->get_table_line_type( ).
          IF lo_line->kind <> cl_abap_typedescr=>kind_struct.
            CONTINUE.
          ENDIF.
          temp36 ?= lo_line.
          lt_comps = temp36->get_components( ).
          LOOP AT lt_comps REFERENCE INTO ls_comp.
            IF ls_comp->name = `%MSG` OR ls_comp->name = `%FAIL`.
              result = abap_true.
              RETURN.
            ENDIF.
          ENDLOOP.
        CATCH cx_root ##NO_HANDLER.
      ENDTRY.
    ENDLOOP.

  ENDMETHOD.

  METHOD msg_get_rap.

    DATA lv_kind TYPE string.
    DATA lv_is_row TYPE abap_bool.
    DATA lt_attri TYPE abap_component_tab.
    DATA temp38 LIKE LINE OF lt_attri.
    DATA ls_attri LIKE REF TO temp38.
      FIELD-SYMBOLS <tab> TYPE any.
      FIELD-SYMBOLS <ftab> TYPE ANY TABLE.
      DATA temp39 TYPE REF TO cl_abap_tabledescr.
      DATA lo_line TYPE REF TO cl_abap_datadescr.
      FIELD-SYMBOLS <row> TYPE ANY.
    lv_kind = rtti_get_type_kind( val ).
    IF lv_kind <> cl_abap_datadescr=>typekind_struct1
        AND lv_kind <> cl_abap_datadescr=>typekind_struct2.
      RETURN.
    ENDIF.

    msg_get_rap_row( EXPORTING val         = val
                               entity_name = entity_name
                     IMPORTING messages    = result
                               is_row      = lv_is_row ).
    IF lv_is_row = abap_true.
      RETURN.
    ENDIF.

    lt_attri = rtti_get_t_attri_by_any( val ).
    LOOP AT lt_attri REFERENCE INTO ls_attri.
      ASSIGN COMPONENT ls_attri->name OF STRUCTURE val TO <tab>.
      IF sy-subrc <> 0.
        CONTINUE.
      ENDIF.
      IF rtti_get_type_kind( <tab> ) <> cl_abap_datadescr=>typekind_table.
        CONTINUE.
      ENDIF.

      " guarded like data_render_tab, msg_get_internal and
      " data_get_headline - and here the symbol is LOOP-CARRIED, so an
      " ASSIGN that fails leaves it on the PREVIOUS component's table and
      " the rows below would be read out of that one
      UNASSIGN <ftab>.
      ASSIGN <tab> TO <ftab>.
      IF <ftab> IS NOT ASSIGNED.
        CONTINUE.
      ENDIF.

      " the row kind is a property of the table TYPE - decided once per
      " table, not asked of every row (same idea as msg_get_internal_tab)
      temp39 ?= ls_attri->type.
      lo_line = temp39->get_table_line_type( ).
      LOOP AT <ftab> ASSIGNING <row>.
        IF lo_line->type_kind = cl_abap_datadescr=>typekind_oref.
          IF <row> IS NOT INITIAL.
            TRY.
                INSERT LINES OF msg_get_t( <row> ) INTO TABLE result.
              CATCH cx_root ##NO_HANDLER.
            ENDTRY.
          ENDIF.
        ELSE.
          INSERT LINES OF msg_get_rap( val         = <row>
                                       entity_name = ls_attri->name ) INTO TABLE result.
        ENDIF.
      ENDLOOP.
    ENDLOOP.

  ENDMETHOD.

  METHOD msg_get_rap_row.
    DATA lv_meta_built TYPE abap_bool.
    DATA lt_meta TYPE ty_t_name_value.
    FIELD-SYMBOLS <msg> TYPE any.
            DATA lt_one TYPE zabapdoc_cl_adoc_docx_context=>ty_t_msg.
            FIELD-SYMBOLS <m> LIKE LINE OF lt_one.
    FIELD-SYMBOLS <fail> TYPE any.
      FIELD-SYMBOLS <cause> TYPE any.
        DATA lv_cause TYPE i.
        DATA lv_text TYPE string.
        DATA temp40 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_msg.
    CLEAR messages.
    is_row = abap_false.

    " the meta block is built LAZILY: msg_get_rap_meta walks the row's
    " components three times over (element/action/tky scans), and the
    " common row in a RAP response table carries neither a filled %MSG nor
    " a %FAIL - building the block up front threw that work away per row

    ASSIGN COMPONENT `%MSG` OF STRUCTURE val TO <msg>.
    IF sy-subrc = 0.
      is_row = abap_true.
      IF <msg> IS NOT INITIAL.
        lt_meta = msg_get_rap_meta( val ).
        lv_meta_built = abap_true.
        TRY.
            lt_one = msg_get_t( <msg> ).
            LOOP AT lt_one ASSIGNING <m>.
              <m>-t_meta = lt_meta.
            ENDLOOP.
            INSERT LINES OF lt_one INTO TABLE messages.
          CATCH cx_root ##NO_HANDLER.
        ENDTRY.
      ENDIF.
    ENDIF.

    ASSIGN COMPONENT `%FAIL` OF STRUCTURE val TO <fail>.
    IF sy-subrc = 0.
      is_row = abap_true.
      ASSIGN COMPONENT `CAUSE` OF STRUCTURE <fail> TO <cause>.
      IF sy-subrc = 0.
        IF lv_meta_built = abap_false.
          lt_meta = msg_get_rap_meta( val ).
        ENDIF.
        " %FAIL-CAUSE is the enumeration IF_ABAP_BEHV=>T_FAIL_CAUSE (base
        " type i). An enumerated value does not convert to i - a plain MOVE
        " is the runtime error UC_OBJECTS_NOT_CONVERTIBLE - so it is read by
        " its name (a string template writes the name) and mapped to the
        " base value. Type kind `k` is the enumeration (literal: the
        " constant typekind_enum does not exist on 7.02).
        IF cl_abap_typedescr=>describe_by_data( <cause> )->type_kind = `k`.
          lv_cause = msg_get_rap_cause_value( |{ <cause> }| ).
        ELSE.
          lv_cause = <cause>.
        ENDIF.
        lv_text = msg_get_rap_fail_text( lv_cause ).
        IF entity_name IS NOT INITIAL.
          lv_text = |{ entity_name }: { lv_text }|.
        ENDIF.
        CLEAR temp40.
        temp40-type = `E`.
        temp40-text = lv_text.
        temp40-t_meta = lt_meta.
        INSERT temp40 INTO TABLE messages.
      ENDIF.
    ENDIF.
  ENDMETHOD.

  METHOD get_comp_str.

    " printable first, then the assignment: the component comes out of a
    " structure this class did not declare, and a table or a nested
    " structure into a string is a MOVE type conflict, not an exception -
    " see msg_map, which learnt it the expensive way.
    " One chained AND and not the nested IFs z2ui5_cl_ui5_handler=>
    " request_context_info argues for: abaplint's if_in_if refuses the
    " nesting here (nothing sits between the two tests), and the second
    " operand is safe on a failed ASSIGN either way - ABAP evaluates a
    " logical expression left to right and stops once the result is decided
    FIELD-SYMBOLS <comp> TYPE any.
    ASSIGN COMPONENT comp OF STRUCTURE val TO <comp>.
    IF sy-subrc = 0 AND rtti_check_printable( <comp> ) = abap_true.
      result = <comp>.
    ENDIF.

  ENDMETHOD.

  METHOD scan_flag_prefix.

    DATA lv_kind TYPE string.
    DATA temp41 TYPE string.
    DATA lv_prefix LIKE temp41.
    DATA lv_off TYPE i.
      FIELD-SYMBOLS <sub> TYPE any.
    DATA lv_len TYPE i.
    DATA lt_attri TYPE abap_component_tab.
    DATA temp42 LIKE LINE OF lt_attri.
    DATA ls_attri LIKE REF TO temp42.
      FIELD-SYMBOLS <flag> TYPE any.
    lv_kind = rtti_get_type_kind( val ).
    IF lv_kind <> cl_abap_datadescr=>typekind_struct1
        AND lv_kind <> cl_abap_datadescr=>typekind_struct2.
      RETURN.
    ENDIF.

    " a `-` in the prefix is a path, not part of a component name - no
    " component name can contain one: %ELEMENT-<field> and
    " %OP-%ACTION-<name> are components of the NESTED structures %ELEMENT
    " and %OP-%ACTION. Compared against the row's own component names, the
    " two RAP prefixes never matched, and no message ever carried its
    " element or action
    temp41 = prefix.
    lv_prefix = temp41.
    lv_off = find( val = lv_prefix
                         sub = `-` ).
    IF lv_off >= 0.
      ASSIGN COMPONENT lv_prefix(lv_off) OF STRUCTURE val TO <sub>.
      IF sy-subrc <> 0.
        RETURN.
      ENDIF.
      result = scan_flag_prefix( val    = <sub>
                                 prefix = substring( val = lv_prefix
                                                     off = lv_off + 1 ) ).
      RETURN.
    ENDIF.

    lv_len = strlen( lv_prefix ).
    lt_attri = rtti_get_t_attri_by_any( val ).
    LOOP AT lt_attri REFERENCE INTO ls_attri.
      IF strlen( ls_attri->name ) <= lv_len.
        CONTINUE.
      ENDIF.
      IF NOT ( lv_len = 0 OR ls_attri->name(lv_len) = lv_prefix ).
        CONTINUE.
      ENDIF.
      ASSIGN COMPONENT ls_attri->name OF STRUCTURE val TO <flag>.
      IF sy-subrc <> 0 OR <flag> IS INITIAL.
        CONTINUE.
      ENDIF.
      INSERT ls_attri->name+lv_len INTO TABLE result.
    ENDLOOP.

  ENDMETHOD.

  METHOD msg_get_rap_element.

    DATA lt_suffix TYPE string_table.
    lt_suffix = scan_flag_prefix( val       = val
                                        prefix = `%ELEMENT-` ).
    result = concat_lines_of( table = lt_suffix
                              sep   = `, ` ).

  ENDMETHOD.

  METHOD msg_get_rap_state_area.

    result = get_comp_str( val     = val
                           comp = `%STATE_AREA` ).

  ENDMETHOD.

  METHOD msg_get_rap_action.

    DATA lt_suffix TYPE string_table.
    DATA temp43 TYPE string.
    DATA temp44 TYPE string.
    lt_suffix = scan_flag_prefix( val       = val
                                        prefix = `%OP-%ACTION-` ).
    CLEAR temp43.
    READ TABLE lt_suffix INTO temp44 INDEX 1.
    IF sy-subrc = 0.
      temp43 = temp44.
    ENDIF.
    result = temp43.

  ENDMETHOD.

  METHOD msg_get_rap_pid.

    result = get_comp_str( val     = val
                           comp = `%PID` ).

  ENDMETHOD.

  METHOD msg_get_rap_cid.

    result = get_comp_str( val     = val
                           comp = `%CID` ).

  ENDMETHOD.

  METHOD msg_get_rap_tky.

    FIELD-SYMBOLS <tky> TYPE any.
    ASSIGN COMPONENT `%TKY` OF STRUCTURE val TO <tky>.
    IF sy-subrc <> 0 OR <tky> IS INITIAL.
      RETURN.
    ENDIF.
    result = msg_get_rap_flatten( <tky> ).

  ENDMETHOD.

  METHOD msg_get_rap_flatten.

    DATA lv_kind TYPE string.
    DATA lt_attri TYPE abap_component_tab.
    DATA lt_part TYPE string_table.
    DATA temp45 LIKE LINE OF lt_attri.
    DATA ls_attri LIKE REF TO temp45.
      FIELD-SYMBOLS <comp> TYPE any.
      DATA lv_sub_kind TYPE string.
        DATA lv_sub TYPE string.
            DATA lv_str TYPE string.
            DATA temp46 LIKE LINE OF lt_part.
    lv_kind = rtti_get_type_kind( val ).
    IF lv_kind <> cl_abap_datadescr=>typekind_struct1
        AND lv_kind <> cl_abap_datadescr=>typekind_struct2.
      RETURN.
    ENDIF.

    lt_attri = rtti_get_t_attri_by_any( val ).

    LOOP AT lt_attri REFERENCE INTO ls_attri.
      ASSIGN COMPONENT ls_attri->name OF STRUCTURE val TO <comp>.
      IF sy-subrc <> 0.
        CONTINUE.
      ENDIF.

      lv_sub_kind = rtti_get_type_kind( <comp> ).
      IF lv_sub_kind = cl_abap_datadescr=>typekind_struct1
          OR lv_sub_kind = cl_abap_datadescr=>typekind_struct2.
        lv_sub = msg_get_rap_flatten( <comp> ).
        IF lv_sub IS NOT INITIAL.
          INSERT lv_sub INTO TABLE lt_part.
        ENDIF.
      ELSEIF <comp> IS NOT INITIAL AND rtti_check_printable( <comp> ) = abap_true.
        " the printable test does what the TRY around this could not: a
        " TABLE component into the string below is a MOVE type conflict and
        " therefore a runtime error, which no CATCH takes (see msg_map). The
        " TRY stays for the conversions that ARE class-based - a character
        " value the packed/numeric target refuses
        TRY.
            lv_str = <comp>.
            temp46 = |{ ls_attri->name }={ lv_str }|.
            INSERT temp46 INTO TABLE lt_part.
          CATCH cx_root ##NO_HANDLER.
        ENDTRY.
      ENDIF.
    ENDLOOP.

    result = concat_lines_of( table = lt_part
                              sep   = `, ` ).

  ENDMETHOD.

  METHOD msg_get_rap_meta.

    DATA lv TYPE string.
      DATA temp47 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.
      DATA temp48 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.
      DATA temp49 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.
      DATA temp50 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.
      DATA temp51 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.
      DATA temp52 TYPE zabapdoc_cl_adoc_docx_context=>ty_s_name_value.

    lv = msg_get_rap_element( val ).
    IF lv IS NOT INITIAL.
      CLEAR temp47.
      temp47-n = `element`.
      temp47-v = lv.
      INSERT temp47 INTO TABLE result.
    ENDIF.

    lv = msg_get_rap_state_area( val ).
    IF lv IS NOT INITIAL.
      CLEAR temp48.
      temp48-n = `state_area`.
      temp48-v = lv.
      INSERT temp48 INTO TABLE result.
    ENDIF.

    lv = msg_get_rap_action( val ).
    IF lv IS NOT INITIAL.
      CLEAR temp49.
      temp49-n = `action`.
      temp49-v = lv.
      INSERT temp49 INTO TABLE result.
    ENDIF.

    lv = msg_get_rap_pid( val ).
    IF lv IS NOT INITIAL.
      CLEAR temp50.
      temp50-n = `pid`.
      temp50-v = lv.
      INSERT temp50 INTO TABLE result.
    ENDIF.

    lv = msg_get_rap_cid( val ).
    IF lv IS NOT INITIAL.
      CLEAR temp51.
      temp51-n = `cid`.
      temp51-v = lv.
      INSERT temp51 INTO TABLE result.
    ENDIF.

    lv = msg_get_rap_tky( val ).
    IF lv IS NOT INITIAL.
      CLEAR temp52.
      temp52-n = `tky`.
      temp52-v = lv.
      INSERT temp52 INTO TABLE result.
    ENDIF.

  ENDMETHOD.

  METHOD msg_get_rap_fail_text.
    " the base values of IF_ABAP_BEHV=>T_FAIL_CAUSE, read on an S/4HANA
    " system (2026-11-13) - HTTP-like codes, not a running number
    DATA temp53 TYPE string.
    CASE cause.
      WHEN 0.
        temp53 = `Operation failed`.
      WHEN 401.
        temp53 = `Authorization failure`.
      WHEN 404.
        temp53 = `Entity not found`.
      WHEN 409.
        temp53 = `Concurrent modification`.
      WHEN 423.
        temp53 = `Entity is locked`.
      WHEN 424.
        temp53 = `Dependent operation failed`.
      WHEN 501.
        temp53 = `Operation not implemented`.
      WHEN 4221.
        temp53 = `Operation disabled`.
      WHEN 4222.
        temp53 = `Entity is read-only`.
      WHEN OTHERS.
        temp53 = |Operation failed (cause code { cause })|.
    ENDCASE.
    result = temp53.
  ENDMETHOD.

  METHOD zip_pack.

    DATA lo_zip TYPE REF TO object.
        DATA ls_file LIKE LINE OF files.
        DATA x TYPE REF TO cx_root.

    TRY.

        CREATE OBJECT lo_zip TYPE ('CL_ABAP_ZIP').
        LOOP AT files INTO ls_file.
          CALL METHOD lo_zip->('ADD')
            EXPORTING
              name    = ls_file-name
              content = ls_file-content.
        ENDLOOP.
        CALL METHOD lo_zip->('SAVE')
          RECEIVING
            zip = result.

      CATCH cx_root INTO x.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error EXPORTING val = x.
    ENDTRY.

  ENDMETHOD.

  METHOD zip_unpack.

    CONSTANTS lc_signature TYPE x LENGTH 2 VALUE '504B'.
    DATA lo_zip    TYPE REF TO object.
    DATA lv_name   TYPE string.
    DATA lv_error  TYPE string.
    DATA ls_result LIKE LINE OF result.

    FIELD-SYMBOLS <files> TYPE ANY TABLE.
    FIELD-SYMBOLS <file>  TYPE any.
    FIELD-SYMBOLS <name>  TYPE any.
        DATA x TYPE REF TO cx_root.

    " every ZIP archive starts with PK. Checked here, for the same answer
    " on every runtime: what the ZIP class does with other bytes differs,
    " and the transpiled one takes them without a word
    IF xstrlen( val ) < 4 OR val(2) <> lc_signature.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = `ZIP_PARSE_ERROR - the data is no ZIP archive`.
    ENDIF.

    TRY.

        CREATE OBJECT lo_zip TYPE ('CL_ABAP_ZIP').
        " LOAD and GET report a broken archive with a classic exception -
        " not taken here, it ends the program with a dump, and a file a
        " user uploads is broken often enough (cut off, or damaged)
        CALL METHOD lo_zip->('LOAD')
          EXPORTING
            zip             = val
          EXCEPTIONS
            zip_parse_error = 1
            OTHERS          = 2.
        IF sy-subrc <> 0.
          lv_error = `ZIP_PARSE_ERROR - the data is no ZIP archive`.
        ELSE.
          ASSIGN lo_zip->('FILES') TO <files>.
          LOOP AT <files> ASSIGNING <file>.
            ASSIGN COMPONENT `NAME` OF STRUCTURE <file> TO <name>.
            lv_name = <name>.

            CLEAR ls_result.
            ls_result-name = lv_name.
            CALL METHOD lo_zip->('GET')
              EXPORTING
                name                    = lv_name
              IMPORTING
                content                 = ls_result-content
              EXCEPTIONS
                zip_index_error         = 1
                zip_decompression_error = 2
                OTHERS                  = 3.
            IF sy-subrc <> 0.
              lv_error = |ZIP_PARSE_ERROR - the file { lv_name } of the archive cannot be unpacked|.
              EXIT.
            ENDIF.
            INSERT ls_result INTO TABLE result.
          ENDLOOP.
        ENDIF.

      CATCH cx_root INTO x.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = `ZIP_PARSE_ERROR - the ZIP archive cannot be read`
            previous = x.
    ENDTRY.

    " raised behind the TRY: in it, the handler above would wrap it again
    IF lv_error IS NOT INITIAL.
      CLEAR result.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = lv_error.
    ENDIF.

  ENDMETHOD.

  METHOD c_escape_html.

    " the ampersand first: escaping it afterwards would hit the ones the
    " replacements below have just written. The common value carries none
    " of the five characters - skip the copies then
    result = val.
    IF result NA `&<>"'`.
      RETURN.
    ENDIF.
    result = replace( val = result sub = `&` with = `&amp;` occ = 0 ).
    result = replace( val = result sub = `<` with = `&lt;` occ = 0 ).
    result = replace( val = result sub = `>` with = `&gt;` occ = 0 ).
    result = replace( val = result sub = `"` with = `&quot;` occ = 0 ).
    result = replace( val = result sub = `'` with = `&#39;` occ = 0 ).

  ENDMETHOD.

  METHOD c_unescape_xml.

    DATA lv_pos TYPE i.

    DATA temp54 TYPE string.
    DATA lv_val LIKE temp54.
    DATA lv_len TYPE i.
      DATA lv_amp TYPE i.
      DATA lv_semi TYPE i.
      DATA lv_char TYPE string.
    temp54 = val.
    lv_val = temp54.
    IF lv_val NS `&`.
      result = lv_val.
      RETURN.
    ENDIF.

    lv_len = strlen( lv_val ).
    WHILE lv_pos < lv_len.
      lv_amp = find( val = lv_val
                           sub = `&`
                           off = lv_pos ).
      IF lv_amp < 0.
        result = result && substring( val = lv_val
                                      off = lv_pos ).
        RETURN.
      ENDIF.
      result = result && substring( val = lv_val
                                    off = lv_pos
                                    len = lv_amp - lv_pos ).

      " a reference is short: `&#x10FFFF;` is the longest one there is
      lv_semi = find( val = lv_val
                            sub = `;`
                            off = lv_amp ).
      lv_char = ``.
      IF lv_semi > lv_amp + 1 AND lv_semi - lv_amp <= 10.
        lv_char = c_unescape_xml_reference( substring( val = lv_val
                                                       off = lv_amp + 1
                                                       len = lv_semi - lv_amp - 1 ) ).
      ENDIF.
      IF lv_char IS INITIAL.
        result = result && `&`.
        lv_pos = lv_amp + 1.
      ELSE.
        result = result && lv_char.
        lv_pos = lv_semi + 1.
      ENDIF.
    ENDWHILE.

  ENDMETHOD.

  METHOD c_unescape_xml_reference.

    DATA lv_code   TYPE i.
    DATA lv_digits TYPE string.
    DATA lv_hex    TYPE string.
    DATA lv_byte   TYPE i.
    DATA lv_x      TYPE x LENGTH 1.
    TYPES temp1 TYPE STANDARD TABLE OF i WITH DEFAULT KEY.
DATA lt_byte   TYPE temp1.
      DATA lv_i TYPE i.
      DATA temp55 LIKE LINE OF lt_byte.
      DATA temp56 LIKE LINE OF lt_byte.
      DATA temp57 LIKE LINE OF lt_byte.
      DATA temp58 LIKE LINE OF lt_byte.
      DATA temp59 LIKE LINE OF lt_byte.
      DATA temp60 LIKE LINE OF lt_byte.
      DATA temp61 LIKE LINE OF lt_byte.
      DATA temp62 LIKE LINE OF lt_byte.
      DATA temp63 LIKE LINE OF lt_byte.
        DATA temp64 TYPE xstring.

    CASE name.
      WHEN `lt`.
        result = `<`.
        RETURN.
      WHEN `gt`.
        result = `>`.
        RETURN.
      WHEN `amp`.
        result = `&`.
        RETURN.
      WHEN `quot`.
        result = `"`.
        RETURN.
      WHEN `apos`.
        result = `'`.
        RETURN.
    ENDCASE.

    IF strlen( name ) < 2 OR name(1) <> `#`.
      RETURN.
    ENDIF.
    IF name+1(1) = `x` OR name+1(1) = `X`.
      lv_digits = to_upper( substring( val = name
                                       off = 2 ) ).
      IF lv_digits IS INITIAL OR lv_digits CN `0123456789ABCDEF` OR strlen( lv_digits ) > 6.
        RETURN.
      ENDIF.
      lv_i = 0.
      WHILE lv_i < strlen( lv_digits ).
        lv_code = lv_code * 16 + find( val = `0123456789ABCDEF`
                                       sub = lv_digits+lv_i(1) ).
        lv_i = lv_i + 1.
      ENDWHILE.
    ELSE.
      lv_digits = substring( val = name
                             off = 1 ).
      IF lv_digits CN `0123456789` OR strlen( lv_digits ) > 7.
        RETURN.
      ENDIF.
      lv_code = lv_digits.
    ENDIF.

    " what XML 1.0 allows: tab, LF, CR, from U+0020 on - no surrogate
    " halves, no U+FFFE and U+FFFF, nothing above U+10FFFF
    IF lv_code < 32 AND lv_code <> 9 AND lv_code <> 10 AND lv_code <> 13.
      RETURN.
    ENDIF.
    IF ( lv_code >= 55296 AND lv_code <= 57343 ) OR lv_code = 65534 OR lv_code = 65535 OR lv_code > 1114111.
      RETURN.
    ENDIF.

    " the code point as UTF-8 bytes, decoded by the codepage API
    IF lv_code < 128.
      INSERT lv_code INTO TABLE lt_byte.
    ELSEIF lv_code < 2048.
      temp55 = 192 + lv_code DIV 64.
      INSERT temp55 INTO TABLE lt_byte.
      temp56 = 128 + lv_code MOD 64.
      INSERT temp56 INTO TABLE lt_byte.
    ELSEIF lv_code < 65536.
      temp57 = 224 + lv_code DIV 4096.
      INSERT temp57 INTO TABLE lt_byte.
      temp58 = 128 + ( lv_code DIV 64 ) MOD 64.
      INSERT temp58 INTO TABLE lt_byte.
      temp59 = 128 + lv_code MOD 64.
      INSERT temp59 INTO TABLE lt_byte.
    ELSE.
      temp60 = 240 + lv_code DIV 262144.
      INSERT temp60 INTO TABLE lt_byte.
      temp61 = 128 + ( lv_code DIV 4096 ) MOD 64.
      INSERT temp61 INTO TABLE lt_byte.
      temp62 = 128 + ( lv_code DIV 64 ) MOD 64.
      INSERT temp62 INTO TABLE lt_byte.
      temp63 = 128 + lv_code MOD 64.
      INSERT temp63 INTO TABLE lt_byte.
    ENDIF.
    LOOP AT lt_byte INTO lv_byte.
      lv_x = lv_byte.
      lv_hex = |{ lv_hex }{ lv_x }|.
    ENDLOOP.
    TRY.
        temp64 = lv_hex.
        result = conv_get_string_by_xstring( temp64 ).
      CATCH zabapdoc_cx_adoc_docx_error.
        " no codepage API: the reference stays as it is written
        CLEAR result.
    ENDTRY.

  ENDMETHOD.

  METHOD c_escape_xml.
          DATA temp65 TYPE xstring.
      DATA lv_off TYPE i.
      DATA lv_len TYPE i.

    " one CA scan up front: replace( occ = 0 ) copies the whole string on
    " every call even when nothing matches, and a value without any special
    " character is the COMMON case - that made every attribute value pay for
    " seven full copies. A value that does carry one still runs all seven
    " replaces below, unchanged
    IF gv_xml_escape_specials IS INITIAL.
      " the XML-illegal control characters as one string, so the CA scan
      " stays a single statement; built from their UTF-8 bytes. Behind them
      " the two non-characters U+FFFE and U+FFFF (EF BF BE, EF BF BF): a
      " legacy long text through a broken codepage conversion carries them,
      " and the XMLView parser refuses the whole document for one of them
      TRY.
          temp65 = `000102030405060708` && `0B0C` && `0E0F101112131415161718191A1B1C1D1E1F`
&& `EFBFBE` && `EFBFBF`.
          gv_xml_escape_controls = conv_get_string_by_xstring(
              temp65 ).
        CATCH zabapdoc_cx_adoc_docx_error.
          " No codepage API here (UNSUPPORTED_CODEPAGE_API). Degrade instead of
          " failing: the set stays empty, the CA scan below then matches no
          " control character and the drop loop never runs, while `&`, `<`, `>`,
          " `"`, newline, CR and tab are escaped exactly as before. Dropping
          " those 30 exotic bytes is a repair for legacy long texts, not a
          " correctness requirement of the view - so losing it must not cost
          " the render. Before this, a missing class raised out of the utility
          " and took down every view on the first escape of the process.
          CLEAR gv_xml_escape_controls.
      ENDTRY.
      gv_xml_escape_specials = |&<>"{ cv_char_util_newline }{ cv_char_util_cr_lf(1) }{ cv_char_util_horizontal_tab }| &&
          gv_xml_escape_controls.
    ENDIF.
    result = val.
    IF result NA gv_xml_escape_specials.
      RETURN.
    ENDIF.

    result = replace( val  = result
                      sub  = `&`
                      with = `&amp;`
                      occ  = 0 ).
    result = replace( val  = result
                      sub  = `<`
                      with = `&lt;`
                      occ  = 0 ).
    result = replace( val  = result
                      sub  = `>`
                      with = `&gt;`
                      occ  = 0 ).
    result = replace( val  = result
                      sub  = `"`
                      with = `&quot;`
                      occ  = 0 ).
    " whitespace as character references - a literal LF/CR/TAB in an attribute
    " value is turned into a plain space by XML attribute-value normalization,
    " so line breaks (e.g. a two-line noDataText) would silently disappear
    result = replace( val  = result
                      sub  = cv_char_util_newline
                      with = `&#xA;`
                      occ  = 0 ).
    result = replace( val  = result
                      sub  = cv_char_util_cr_lf(1)
                      with = `&#xD;`
                      occ  = 0 ).
    result = replace( val  = result
                      sub  = cv_char_util_horizontal_tab
                      with = `&#x9;`
                      occ  = 0 ).

    " what is left of the control range is illegal in XML 1.0 outright -
    " U+0000-U+0008, U+000B, U+000C, U+000E-U+001F cannot even be written
    " as character references, and UI5's XMLView parser rejects the whole
    " document over one such byte (a form feed or record separator out of a
    " legacy long text blanks the view). They carry no meaning in an
    " attribute value, so they are dropped. Only reached for a value that
    " passed the CA scan above - see gv_xml_escape_specials
    IF result CA gv_xml_escape_controls.
      " one replace per character, no regex: [[:cntrl:]] is not a class every
      " runtime this code runs on knows (the transpiled one left every byte
      " in place), and this branch is the rare one
      lv_off = 0.
      lv_len = strlen( gv_xml_escape_controls ).
      WHILE lv_off < lv_len.
        result = replace( val  = result
                          sub  = gv_xml_escape_controls+lv_off(1)
                          with = ``
                          occ  = 0 ).
        lv_off = lv_off + 1.
      ENDWHILE.
    ENDIF.

  ENDMETHOD.

  METHOD num_round.

    DATA lv_factor TYPE decfloat34 VALUE 1.
    DATA lv_sign TYPE decfloat34 VALUE 1.
    DATA lv_abs TYPE decfloat34.
    DATA lv_rounded TYPE decfloat34.
    DATA lv_half TYPE decfloat34 VALUE '0.5'.
    DATA temp66 TYPE string.
    DATA lv_mode TYPE string.
    DATA lv_frac TYPE decfloat34.

    DO decimals TIMES.
      lv_factor = lv_factor * 10.
    ENDDO.

    IF val < 0.
      lv_sign = -1.
    ENDIF.

    lv_abs = val * lv_sign * lv_factor.
    temp66 = mode.
    lv_mode = to_upper( temp66 ).

    lv_rounded = trunc( lv_abs ).

    lv_frac = frac( lv_abs ).

    CASE lv_mode.
      WHEN `UP`.
        IF lv_frac > 0.
          lv_rounded = lv_rounded + 1.
        ENDIF.
      WHEN `DOWN`.
        " truncation is already rounding toward zero
      WHEN `CEILING`.
        " toward plus infinity: away from zero for a positive value only
        IF lv_frac > 0 AND lv_sign > 0.
          lv_rounded = lv_rounded + 1.
        ENDIF.
      WHEN `FLOOR`.
        " toward minus infinity: away from zero for a negative value only
        IF lv_frac > 0 AND lv_sign < 0.
          lv_rounded = lv_rounded + 1.
        ENDIF.
      WHEN `HALF_DOWN`.
        IF lv_frac > lv_half.
          lv_rounded = lv_rounded + 1.
        ENDIF.
      WHEN `HALF_EVEN`.
        " the tie goes to the even neighbour
        IF lv_frac > lv_half
            OR ( lv_frac = lv_half AND frac( lv_rounded / 2 ) <> 0 ).
          lv_rounded = lv_rounded + 1.
        ENDIF.
      WHEN OTHERS.
        IF lv_frac >= lv_half.
          lv_rounded = lv_rounded + 1.
        ENDIF.
    ENDCASE.

    " no minus sign on a result that rounded to zero
    IF lv_rounded = 0.
      result = 0.
      RETURN.
    ENDIF.

    result = lv_rounded * lv_sign / lv_factor.

  ENDMETHOD.

  METHOD cur_get_decimals.

    " one answer to one question: this method had a read of its own that
    " said two for every currency where the table cannot be read, while
    " currency_get_decimals answers from ISO 4217 there (JPY 0, KWD 3)
    result = currency_get_decimals( val ).

  ENDMETHOD.

  METHOD cur_amount_to_external.

    DATA lv_dec LIKE decimals.
    DATA lv_factor TYPE decfloat34 VALUE 1.
    lv_dec = decimals.
    IF lv_dec < 0.
      lv_dec = cur_get_decimals( currency ).
    ENDIF.


    IF lv_dec < 2.
      DO 2 - lv_dec TIMES.
        lv_factor = lv_factor * 10.
      ENDDO.
      result = val * lv_factor.
    ELSEIF lv_dec > 2.
      DO lv_dec - 2 TIMES.
        lv_factor = lv_factor * 10.
      ENDDO.
      result = val / lv_factor.
    ELSE.
      result = val * lv_factor.
    ENDIF.

  ENDMETHOD.

  METHOD conv_get_text_by_user.

    DATA lv_value    TYPE decfloat34.
    DATA lv_rounded  TYPE decfloat34.
    DATA lv_decimals TYPE i.
    DATA lv_text     TYPE string.
    DATA lr_number   TYPE REF TO data.

    " typed numeric: the format NUMBER = is checked statically, not for TYPE any
    FIELD-SYMBOLS <number> TYPE p.

    DATA lv_kind TYPE string.
      DATA lv_date TYPE d.
      DATA lv_time TYPE t.
      DATA lv_dot TYPE i.
    lv_kind = rtti_get_type_kind( val ).

    IF lv_kind = cv_typedescr_typekind_date.
      lv_date = val.
      IF lv_date IS NOT INITIAL.
        result = |{ lv_date DATE = USER }|.
      ENDIF.
      RETURN.
    ENDIF.

    IF lv_kind = cv_typedescr_typekind_time.
      lv_time = val.
      result = |{ lv_time TIME = USER }|.
      RETURN.
    ENDIF.

    " a number, or a text that is one: what is no number stays as it is.
    " A string of blanks is as empty as a text field of blanks - converted,
    " it is the number 0 and was shown as `0`
    IF lv_kind = cv_typedescr_typekind_char OR lv_kind = cv_typedescr_typekind_string.
      lv_text = val.
      IF lv_text CO ` `.
        RETURN.
      ENDIF.
    ENDIF.
    TRY.
        lv_value = val.
      CATCH cx_root.
        result = |{ val }|.
        RETURN.
    ENDTRY.

    lv_decimals = decimals.
    IF currency IS NOT INITIAL.
      lv_value = cur_amount_to_external( val      = lv_value
                                         currency = currency ).
      IF lv_decimals < 0.
        lv_decimals = cur_get_decimals( currency ).
      ENDIF.
    ELSEIF unit IS NOT INITIAL AND lv_decimals < 0.
      lv_decimals = unit_get_decimals( unit ).
    ENDIF.

    IF lv_decimals < 0.
      " as many decimals as the value has, without the zeros at its end
      lv_text = |{ lv_value }|.
      lv_dot = find( val = lv_text
                           sub = `.` ).
      lv_decimals = 0.
      IF lv_dot >= 0 AND find( val = lv_text
                               sub = `E` ) < 0.
        lv_decimals = strlen( lv_text ) - lv_dot - 1.
      ENDIF.
    ENDIF.
    IF lv_decimals > 14.
      lv_decimals = 14.
    ENDIF.

    " a packed number of that many decimals: NUMBER = USER shows all of
    " them, with the separators of the user. It has 31 digits: a number
    " with more of them (20 digits and 14 decimals) does not fit and comes
    " back as it is, instead of leaving as an overflow. Rounded into a
    " variable of the same type first: an overflow while a RETURNING value
    " is handed over to its target is a runtime error no CATCH reaches
    CREATE DATA lr_number TYPE p LENGTH 16 DECIMALS lv_decimals.
    ASSIGN lr_number->* TO <number>.
    TRY.
        lv_rounded = num_round( val      = lv_value
                                decimals = lv_decimals ).
        <number> = lv_rounded.
        result = |{ <number> NUMBER = USER }|.
      CATCH cx_root.
        result = |{ lv_value }|.
    ENDTRY.

  ENDMETHOD.

  METHOD currency_get_decimals.

    DATA lr_row TYPE REF TO data.
    FIELD-SYMBOLS <row>  TYPE any.
    FIELD-SYMBOLS <comp> TYPE any.
    DATA lv_key TYPE string.
          DATA lv_tab TYPE string.

    result = 2.
    lv_key = to_upper( c_trim( currency ) ).
    IF lv_key IS INITIAL.
      RETURN.
    ENDIF.

    TRY.
        IF check_abap_cloud( ) = abap_true.
          lv_tab = `I_CURRENCY`.
        ELSE.
          lv_tab = `TCURX`.
        ENDIF.
        CREATE DATA lr_row TYPE (lv_tab).
        ASSIGN lr_row->* TO <row>.
        IF check_abap_cloud( ) = abap_true.
          SELECT SINGLE *
            FROM (lv_tab) INTO CORRESPONDING FIELDS OF <row>
            WHERE currency = lv_key.
        ELSE.
          SELECT SINGLE *
            FROM (lv_tab) INTO CORRESPONDING FIELDS OF <row>
            WHERE currkey = lv_key.
        ENDIF.
        IF sy-subrc <> 0.
          RETURN.
        ENDIF.
        ASSIGN COMPONENT `DECIMALS` OF STRUCTURE <row> TO <comp>.
        IF <comp> IS NOT ASSIGNED.
          ASSIGN COMPONENT `CURRDEC` OF STRUCTURE <row> TO <comp>.
        ENDIF.
        IF <comp> IS ASSIGNED.
          result = <comp>.
        ENDIF.
      CATCH cx_root.
        " no table to read (not released, not there): ISO 4217
        result = currency_iso_decimals( lv_key ).
    ENDTRY.

  ENDMETHOD.

  METHOD currency_iso_decimals.

    CASE currency.
      WHEN `BIF` OR `CLP` OR `DJF` OR `GNF` OR `ISK` OR `JPY` OR `KMF` OR `KRW` OR `PYG`
          OR `RWF` OR `UGX` OR `UYI` OR `VND` OR `VUV` OR `XAF` OR `XOF` OR `XPF`.
        result = 0.
      WHEN `BHD` OR `IQD` OR `JOD` OR `KWD` OR `LYD` OR `OMR` OR `TND`.
        result = 3.
      WHEN OTHERS.
        result = 2.
    ENDCASE.

  ENDMETHOD.

  METHOD unit_get_decimals.

    DATA lr_row TYPE REF TO data.
    FIELD-SYMBOLS <row>  TYPE any.
    FIELD-SYMBOLS <comp> TYPE any.
    DATA lv_key TYPE string.
          DATA lv_tab TYPE string.

    result = -1.
    lv_key = to_upper( c_trim( unit ) ).
    IF lv_key IS INITIAL.
      RETURN.
    ENDIF.

    TRY.
        IF check_abap_cloud( ) = abap_true.
          lv_tab = `I_UNITOFMEASURE`.
        ELSE.
          lv_tab = `T006`.
        ENDIF.
        CREATE DATA lr_row TYPE (lv_tab).
        ASSIGN lr_row->* TO <row>.
        IF check_abap_cloud( ) = abap_true.
          SELECT SINGLE *
            FROM (lv_tab) INTO CORRESPONDING FIELDS OF <row>
            WHERE unitofmeasure = lv_key.
        ELSE.
          SELECT SINGLE *
            FROM (lv_tab) INTO CORRESPONDING FIELDS OF <row>
            WHERE msehi = lv_key.
        ENDIF.
        IF sy-subrc <> 0.
          RETURN.
        ENDIF.
        " the decimals for display - the view names them one way, T006 another
        ASSIGN COMPONENT `UNITOFMEASUREDSPNMBROFDCMLS` OF STRUCTURE <row> TO <comp>.
        IF <comp> IS NOT ASSIGNED.
          ASSIGN COMPONENT `DECAN` OF STRUCTURE <row> TO <comp>.
        ENDIF.
        IF <comp> IS ASSIGNED.
          result = <comp>.
        ENDIF.
      CATCH cx_root ##NO_HANDLER.
        " no table to read - unknown
    ENDTRY.

  ENDMETHOD.

  METHOD check_msg_container.

    DATA lv_kind TYPE string.
    DATA temp5 TYPE xsdboolean.
    lv_kind = rtti_get_type_kind( val ).
    temp5 = boolc( lv_kind = cl_abap_datadescr=>typekind_table
OR lv_kind = cl_abap_datadescr=>typekind_struct1
OR lv_kind = cl_abap_datadescr=>typekind_struct2
OR lv_kind = cl_abap_datadescr=>typekind_oref ).
    result = temp5.

  ENDMETHOD.

  METHOD msg_get_by_oref_attri.

    FIELD-SYMBOLS <comp> TYPE any.
    DATA lt_attri_o TYPE abap_attrdescr_tab.
    DATA temp67 LIKE LINE OF lt_attri_o.
    DATA ls_attri_o LIKE REF TO temp67.

    result = is_msg.
    lt_attri_o = rtti_get_t_attri_by_oref( io_obj ).
    LOOP AT lt_attri_o REFERENCE INTO ls_attri_o "#EC CI_SORTSEQ
         WHERE visibility = cv_objectdescr_public.
      " UNASSIGN + IS ASSIGNED, not sy-subrc - the loop-carried case (see
      " error_get_attributes). Here a stale 0 maps the PREVIOUS attribute's
      " value onto this one's name, i.e. a message id, number or placeholder
      " taken from the wrong attribute
      UNASSIGN <comp>.
      ASSIGN io_obj->(ls_attri_o->name) TO <comp>.
      IF <comp> IS NOT ASSIGNED.
        CONTINUE.
      ENDIF.
      result = msg_map( name = ls_attri_o->name
                        val  = <comp>
                        msg  = result ).
    ENDLOOP.

  ENDMETHOD.

  METHOD msg_get_internal_tab.

    " the RAP shape is a property of the ROW TYPE: decided on the first
    " structured row and handed down, not asked of every row - the check
    " describes every table component of a row, which a business table of a
    " few thousand rows paid a few thousand times before the box even
    " decided it carries no message at all
    DATA lv_rap LIKE abap_false.
    DATA lv_first LIKE abap_true.
    FIELD-SYMBOLS <row> TYPE ANY.
        DATA lv_row_kind TYPE string.
    lv_rap = abap_false.
    lv_first = abap_true.
    LOOP AT it_tab ASSIGNING <row>.
      IF lv_first = abap_true.
        lv_first = abap_false.
        lv_row_kind = rtti_get_type_kind( <row> ).
        IF lv_row_kind = cl_abap_datadescr=>typekind_struct1
            OR lv_row_kind = cl_abap_datadescr=>typekind_struct2.
          lv_rap = check_is_rap_struct( <row> ).
        ENDIF.
      ENDIF.
      IF lv_rap = abap_true AND <row> IS NOT INITIAL.
        INSERT LINES OF msg_get_rap( <row> ) INTO TABLE result.
      ELSE.
        INSERT LINES OF msg_get_internal( val          = <row>
                                          iv_check_rap = abap_false ) INTO TABLE result.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD time_get_iso_by_stamp.

    " the statements of ajson's format_timestamp, unchanged - the zone as
    " a C(6) constant, the date and the time initial before the
    " conversion, which leaves them alone for a time stamp it refuses
    CONSTANTS lc_utc TYPE c LENGTH 6 VALUE 'UTC'.

    DATA lv_date TYPE d.
    DATA lv_time TYPE t.

    CONVERT TIME STAMP val TIME ZONE lc_utc
      INTO DATE lv_date TIME lv_time.

    result = |{ lv_date+0(4) }-{ lv_date+4(2) }-{ lv_date+6(2) }T{ lv_time+0(2) }:{ lv_time+2(2) }:{ lv_time+4(2) }Z|.

  ENDMETHOD.

  METHOD msg_get_rap_cause_value.

    " the name of an IF_ABAP_BEHV=>T_FAIL_CAUSE value to its base value;
    " -1 for a name this release does not know, which the text keeps
    " the name in a variable: a SWITCH on to_upper( ) becomes a CASE on it
    " in the 7.02 downport, which 7.02 does not take
    DATA lv_cause TYPE string.
    DATA temp68 TYPE i.
    lv_cause = to_upper( name ).
    CASE lv_cause.
      WHEN `UNSPECIFIC`.
        temp68 = 0.
      WHEN `UNAUTHORIZED`.
        temp68 = 401.
      WHEN `NOT_FOUND`.
        temp68 = 404.
      WHEN `CONFLICT`.
        temp68 = 409.
      WHEN `LOCKED`.
        temp68 = 423.
      WHEN `DEPENDENCY`.
        temp68 = 424.
      WHEN `NOT_IMPLEMENTED`.
        temp68 = 501.
      WHEN `DISABLED`.
        temp68 = 4221.
      WHEN `READONLY`.
        temp68 = 4222.
      WHEN OTHERS.
        temp68 = -1.
    ENDCASE.
    result = temp68.

  ENDMETHOD.

  METHOD conv_get_string_by_xstring_cp.

    DATA conv          TYPE REF TO object.
    DATA conv_codepage TYPE c LENGTH 21.
    DATA conv_in_class TYPE c LENGTH 18.
    DATA lv_encoding   TYPE c LENGTH 20.
    DATA lx_first      TYPE REF TO cx_root.

    CLEAR result.
    invalid = abap_false.

    TRY.

        conv_codepage = `CL_ABAP_CONV_CODEPAGE`.
        CALL METHOD (conv_codepage)=>create_in
          EXPORTING
            codepage = codepage
          RECEIVING
            instance = conv.

        CALL METHOD conv->(`IF_ABAP_CONV_IN~CONVERT`)
          EXPORTING
            source = val
          RECEIVING
            result = result.
        RETURN.

      CATCH cx_sy_conversion_codepage.
        " the API is there and the bytes are not valid in this code page -
        " the classic API would reject them too
        CLEAR result.
        invalid = abap_true.
        RETURN.

      CATCH cx_root INTO lx_first ##NO_HANDLER.
        " deliberate: capturing the cause IS the handling - it is chained into
        " UNSUPPORTED_CODEPAGE_API below if the classic API fails too. Falling
        " through is the point; the modern class is absent on older releases,
        " which is the whole reason both paths exist. A code page the modern
        " class does not know (CX_PARAMETER_INVALID_RANGE) falls through too
    ENDTRY.

    " The classic API. Guarded by its own TRY since 2026-09: it used to be the
    " BODY of the CATCH above, so when it failed too the dynamic-call
    " exception left this method raw. On a release that has neither class -
    " and in any runtime that is not an SAP system, where a dynamic
    " CALL METHOD resolves nothing - that reached the caller as
    " CX_SY_DYN_CALL_ILLEGAL_CLASS, which nothing here catches by name.
    " The view builder is one of those callers and builds its
    " control-character set through this method, so a missing codepage class
    " took down every view render with an exception that named a kernel
    " class rather than the framework.
    TRY.

        conv_in_class = `CL_ABAP_CONV_IN_CE`.
        lv_encoding = encoding.
        CALL METHOD (conv_in_class)=>create
          EXPORTING
            encoding = lv_encoding
          RECEIVING
            conv     = conv.

        CALL METHOD conv->(`CONVERT`)
          EXPORTING
            input = val
          IMPORTING
            data  = result.

      CATCH cx_sy_conversion_codepage.
        CLEAR result.
        invalid = abap_true.

      CATCH cx_root.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val      = |UNSUPPORTED_CODEPAGE_API - neither CL_ABAP_CONV_CODEPAGE | &&
                       |nor CL_ABAP_CONV_IN_CE could convert here|
            previous = lx_first.
    ENDTRY.

  ENDMETHOD.

  METHOD conv_decode_x_base64_abap.

    CONSTANTS lc_alphabet TYPE string VALUE `ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/`.
    DATA lv_byte  TYPE x LENGTH 1.
    DATA lv_bits  TYPE i.
    DATA lv_count TYPE i.
    DATA lv_power TYPE i.
    DATA lv_char  TYPE string.
    " the bytes as hex text, converted once at the end - an xstring has no
    " append operator but CONCATENATE ... IN BYTE MODE
    DATA lv_hex   TYPE string.

    DATA lv_len TYPE i.
    DATA lv_off TYPE i.
      DATA lv_value TYPE i.
        DATA temp69 TYPE string.
    lv_len = strlen( val ).
    lv_off = 0.
    WHILE lv_off < lv_len.
      lv_char = substring( val = val off = lv_off len = 1 ).
      lv_off = lv_off + 1.
      IF lv_char = `=`.
        EXIT.
      ENDIF.
      lv_value = find( val = lc_alphabet sub = lv_char ).
      IF lv_value < 0.
        " a line break of a wrapped encoding is no character of it
        IF lv_char = |\n| OR lv_char = |\r| OR lv_char = ` `.
          CONTINUE.
        ENDIF.
        EXIT.
      ENDIF.
      lv_bits = lv_bits * 64 + lv_value.
      lv_count = lv_count + 6.
      IF lv_count >= 8.
        lv_count = lv_count - 8.
        lv_power = 1.
        DO lv_count TIMES.
          lv_power = lv_power * 2.
        ENDDO.
        lv_byte = lv_bits DIV lv_power.
        lv_bits = lv_bits MOD lv_power.
        temp69 = lv_byte.
        lv_hex = lv_hex && temp69.
      ENDIF.
    ENDWHILE.
    result = lv_hex.

  ENDMETHOD.

  METHOD time_get_stampl_by_iso.

    DATA lv_date     TYPE d.
    DATA lv_time     TYPE t.
    DATA lv_fraction TYPE string.
    DATA lv_offset   TYPE i.
    DATA lv_pos      TYPE i VALUE 19.

    DATA lv_val TYPE string.
    DATA lv_len TYPE i.
    DATA lv_error TYPE string.
    DATA lv_sep TYPE string.
    DATA lv_digits_date TYPE string.
    DATA lv_digits_time TYPE string.
    DATA lv_char TYPE string.
    DATA lv_zone TYPE string.
      DATA lv_sign TYPE string.
      DATA lv_digits_zone TYPE string.
      DATA temp70 TYPE i.
      DATA temp2 TYPE i.
      DATA temp71 TYPE timestampl.
    lv_val = c_trim( val ).
    lv_len = strlen( lv_val ).
    lv_error = |TIME_GET_STAMPL_BY_ISO: { lv_val } is no point in time of the form YYYY-MM-DDThh:mm:ssZ|.

    IF lv_len < 20.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = lv_error.
    ENDIF.
    lv_sep = substring( val = lv_val
                              off = 10
                              len = 1 ).
    lv_digits_date = substring( val = lv_val
                                      len = 4 ) && substring( val = lv_val
                                                              off = 5
                                                              len = 2 ) && substring( val = lv_val
                                                                                      off = 8
                                                                                      len = 2 ).
    lv_digits_time = substring( val = lv_val
                                      off = 11
                                      len = 2 ) && substring( val = lv_val
                                                              off = 14
                                                              len = 2 ) && substring( val = lv_val
                                                                                      off = 17
                                                                                      len = 2 ).
    IF substring( val = lv_val off = 4 len = 1 ) <> `-`
        OR substring( val = lv_val off = 7 len = 1 ) <> `-`
        OR substring( val = lv_val off = 13 len = 1 ) <> `:`
        OR substring( val = lv_val off = 16 len = 1 ) <> `:`
        OR ( lv_sep <> `T` AND lv_sep <> `t` AND lv_sep <> ` ` )
        OR lv_digits_date CN `0123456789`
        OR lv_digits_time CN `0123456789`
        OR check_is_date_valid( substring( val = lv_val
                                           len = 10 ) ) = abap_false
        OR lv_digits_time(2) > `23`
        OR lv_digits_time+2(2) > `59`
        OR lv_digits_time+4(2) > `59`.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = lv_error.
    ENDIF.
    lv_date = lv_digits_date.
    lv_time = lv_digits_time.

    " the fraction: a dot or a comma and digits
    lv_char = substring( val = lv_val
                               off = lv_pos
                               len = 1 ).
    IF lv_char = `.` OR lv_char = `,`.
      lv_pos = lv_pos + 1.
      DO.
        IF lv_pos >= lv_len.
          EXIT.
        ENDIF.
        lv_char = substring( val = lv_val
                             off = lv_pos
                             len = 1 ).
        IF lv_char CN `0123456789`.
          EXIT.
        ENDIF.
        lv_fraction = lv_fraction && lv_char.
        lv_pos = lv_pos + 1.
      ENDDO.
      IF lv_fraction IS INITIAL.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = lv_error.
      ENDIF.
    ENDIF.

    " the zone: Z, or an offset +hh:mm, +hhmm, +hh
    lv_zone = substring( val = lv_val
                               off = lv_pos ).
    IF lv_zone = `Z` OR lv_zone = `z`.
      lv_offset = 0.
    ELSEIF lv_zone IS INITIAL.
      RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
        EXPORTING
          val = |TIME_GET_STAMPL_BY_ISO: { lv_val } has no time zone - Z or an offset|.
    ELSE.
      lv_sign = substring( val = lv_zone
                                 len = 1 ).
      lv_digits_zone = replace( val  = substring( val = lv_zone
                                                        off = 1 )
                                      sub  = `:`
                                      with = ``
                                      occ  = 0 ).
      IF ( lv_sign <> `+` AND lv_sign <> `-` )
          OR lv_digits_zone CN `0123456789`
          OR ( strlen( lv_digits_zone ) <> 2 AND strlen( lv_digits_zone ) <> 4 ).
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = lv_error.
      ENDIF.
      IF strlen( lv_digits_zone ) = 2.
        lv_digits_zone = lv_digits_zone && `00`.
      ENDIF.
      IF lv_digits_zone(2) > `23` OR lv_digits_zone+2(2) > `59`.
        RAISE EXCEPTION TYPE zabapdoc_cx_adoc_docx_error
          EXPORTING
            val = lv_error.
      ENDIF.
      temp70 = lv_digits_zone(2).
      temp2 = lv_digits_zone+2(2).
      lv_offset = temp70 * 3600 + temp2 * 60.
      IF lv_sign = `-`.
        lv_offset = 0 - lv_offset.
      ENDIF.
    ENDIF.

    result = |{ lv_date }{ lv_time }|.
    IF lv_fraction IS NOT INITIAL.
      temp71 = |0.{ substring( val = lv_fraction
len = nmin( val1 = 7
val2 = strlen( lv_fraction ) ) ) }|.
      result = result + temp71.
    ENDIF.

    " local time = UTC + offset
    IF lv_offset > 0.
      result = time_subtract_seconds( time    = result
                                      seconds = lv_offset ).
    ELSEIF lv_offset < 0.
      result = time_add_seconds( time    = result
                                 seconds = 0 - lv_offset ).
    ENDIF.

  ENDMETHOD.

ENDCLASS.
