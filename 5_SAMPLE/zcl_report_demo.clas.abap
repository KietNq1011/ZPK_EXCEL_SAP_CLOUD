"! App mẫu - lớp DUY NHẤT một app phải viết để dùng bộ core: dữ liệu + cấu hình của báo cáo
"! KietNT21/29.12.2026/Add
CLASS zcl_report_demo DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    INTERFACES zif_report_output.

    TYPES tt_language_range TYPE RANGE OF zce_report_demo-languageiso.
    TYPES tt_rows TYPE STANDARD TABLE OF zce_report_demo WITH EMPTY KEY.

    " Tệp gắn trên dòng: khóa của dòng là LanguageISO
    CONSTANTS:
      BEGIN OF c_attachment,
        module_object TYPE zde_module_object VALUE 'DEMO',
        app_id        TYPE zde_app_id VALUE 'REPORT_DEMO',
        key_fields    TYPE string VALUE `LANGUAGEISO`,
      END OF c_attachment.

    "! Range rỗng = mọi ngôn ngữ. Màn hình phải tự chặn trường hợp chưa chọn dòng
    METHODS constructor
      IMPORTING it_language_range TYPE tt_language_range.

    "! Các dòng của danh sách, sắp theo LanguageISO; dùng chung cho query provider và tệp Excel
    CLASS-METHODS read_rows
      IMPORTING it_language_range TYPE tt_language_range
      RETURNING VALUE(rt_rows)    TYPE tt_rows.

  PROTECTED SECTION.
  PRIVATE SECTION.
    " Sheet mẫu trong template REPORT_DEMO, mỗi sheet một cách trình bày
    CONSTANTS:
      BEGIN OF c_template,
        list   TYPE string VALUE `TPL_DEMO`,   " bảng thường
        parent TYPE string VALUE `TPL_PARENT`, " dòng cha, các dòng con nằm dưới: ${rowType:...}
        merge  TYPE string VALUE `TPL_MERGE`,  " ô cha gộp dọc bên trái: ${table:lines.currency|merge}
      END OF c_template.

    " Khớp ${rowType:PARENT} và ${rowType:CHILD} trong TPL_PARENT
    CONSTANTS:
      BEGIN OF c_row_type,
        parent TYPE string VALUE `PARENT`,
        child  TYPE string VALUE `CHILD`,
      END OF c_row_type.

    TYPES:
      BEGIN OF ty_country,
        languageiso TYPE zce_report_demo-languageiso,
        currency    TYPE i_country-countrycurrency,
        country     TYPE i_countrytext-country,
        countryname TYPE i_countrytext-countryname,
        nationality TYPE i_countrytext-nationalitylongname,
      END OF ty_country,
      tt_countries TYPE STANDARD TABLE OF ty_country WITH EMPTY KEY.

    " Tên component thành tag camelCase trong template: country_name -> ${table:lines.countryName}.
    " Cha và con chung một cấu trúc phẳng: tag chỉ có hai cấp mảng.trường, không có bảng lồng bảng
    TYPES:
      BEGIN OF ty_line,
        row_type     TYPE string,
        currency     TYPE string,
        no           TYPE i,
        country      TYPE string,
        country_name TYPE string,
        nationality  TYPE string,
      END OF ty_line,
      tt_lines TYPE STANDARD TABLE OF ty_line WITH EMPTY KEY.

    TYPES:
      BEGIN OF ty_sheet_data,
        language_iso  TYPE string,
        language_name TYPE string,
        country_count TYPE i,
        lines         TYPE tt_lines,
      END OF ty_sheet_data.

    DATA mt_language_range TYPE tt_language_range.

    "! Mỗi ngôn ngữ một sheet danh sách; it_countries đã sắp theo LanguageISO, Country
    METHODS build_list_sheets
      IMPORTING it_rows          TYPE tt_rows
                it_countries     TYPE tt_countries
      RETURNING VALUE(rt_sheets) TYPE zif_report_output=>tt_sheets.

    "! Mỗi ngôn ngữ hai sheet: tiền tệ là cha, quốc gia dùng tiền tệ đó là con
    METHODS build_group_sheets
      IMPORTING it_rows          TYPE tt_rows
                it_countries     TYPE tt_countries
      RETURNING VALUE(rt_sheets) TYPE zif_report_output=>tt_sheets.

    METHODS build_sheet
      IMPORTING is_row          TYPE zce_report_demo
                iv_sheet_name   TYPE string
                iv_template     TYPE string
                it_lines        TYPE tt_lines
      RETURNING VALUE(rs_sheet) TYPE zif_report_output=>ty_sheet.

ENDCLASS.



CLASS zcl_report_demo IMPLEMENTATION.


  METHOD constructor.
    mt_language_range = it_language_range.
  ENDMETHOD.


  METHOD read_rows.
    SELECT language~LanguageISOCode AS languageiso,
           name~LanguageName        AS languagename,
           COUNT( * )               AS countrycount
      FROM I_CountryText AS country
      INNER JOIN I_Language AS language
        ON language~Language = country~Language
      LEFT OUTER JOIN I_LanguageText AS name
        ON  name~LanguageCode = country~Language
        AND name~Language     = @sy-langu
      WHERE language~LanguageISOCode IN @it_language_range
      GROUP BY language~LanguageISOCode, name~LanguageName
      ORDER BY language~LanguageISOCode
      INTO CORRESPONDING FIELDS OF TABLE @rt_rows.
  ENDMETHOD.


  METHOD zif_report_output~get_config.
    rs_config = VALUE #( excel_id       = 'REPORT_DEMO'
                         file_prefix    = `ReportDemo`
                         title          = `Danh sách quốc gia theo ngôn ngữ`
                         mail_scenario  = 'REPORT_DEMO'
                         admin_scenario = 'REPORT_DEMO_ADMIN'
                         log_object     = 'ZREPORT_DEMO'
                         log_subobject  = 'JOB'
                         attachment     = c_attachment ).
  ENDMETHOD.


  METHOD zif_report_output~get_sheets.
    DATA lt_countries TYPE tt_countries.

    DATA(lt_rows) = read_rows( mt_language_range ).

    SELECT language~LanguageISOCode    AS languageiso,
           master~CountryCurrency      AS currency,
           country~Country             AS country,
           country~CountryName         AS countryname,
           country~NationalityLongName AS nationality
      FROM I_CountryText AS country
      INNER JOIN I_Language AS language
        ON language~Language = country~Language
      INNER JOIN I_Country AS master
        ON master~Country = country~Country
      WHERE language~LanguageISOCode IN @mt_language_range
      ORDER BY language~LanguageISOCode, country~Country
      INTO CORRESPONDING FIELDS OF TABLE @lt_countries.

    rt_sheets = build_list_sheets( it_rows      = lt_rows
                                   it_countries = lt_countries ).
    APPEND LINES OF build_group_sheets( it_rows      = lt_rows
                                        it_countries = lt_countries ) TO rt_sheets.
    " Ba sheet của một dòng đứng cạnh nhau: danh sách, cha - con, gộp ô
    SORT rt_sheets STABLE BY line_id.
  ENDMETHOD.


  METHOD build_list_sheets.
    DATA lt_lines TYPE tt_lines.

    LOOP AT it_countries INTO DATA(ls_country).
      DATA(lv_next) = sy-tabix + 1.
      APPEND VALUE #( no           = lines( lt_lines ) + 1
                      country      = ls_country-country
                      country_name = ls_country-countryname
                      nationality  = ls_country-nationality ) TO lt_lines.

      IF line_exists( it_countries[ lv_next ] )
         AND it_countries[ lv_next ]-languageiso = ls_country-languageiso.
        CONTINUE.
      ENDIF.

      " Hết một ngôn ngữ: đóng sheet
      READ TABLE it_rows INTO DATA(ls_row) WITH KEY languageiso = ls_country-languageiso BINARY SEARCH.
      IF sy-subrc = 0.
        APPEND build_sheet( is_row        = ls_row
                            iv_sheet_name = |{ ls_row-languageiso }|
                            iv_template   = c_template-list
                            it_lines      = lt_lines ) TO rt_sheets.
      ENDIF.
      CLEAR lt_lines.
    ENDLOOP.
  ENDMETHOD.


  METHOD build_group_sheets.
    DATA lt_parent_lines TYPE tt_lines.
    DATA lt_merge_lines  TYPE tt_lines.
    DATA lv_parent       TYPE string.
    DATA lv_no           TYPE i.

    " Con của cùng một cha phải đứng liền nhau, nhờ vậy chỉ duyệt một lượt, không cần LOOP lồng LOOP
    DATA(lt_countries) = it_countries.
    SORT lt_countries BY languageiso currency country.

    LOOP AT lt_countries INTO DATA(ls_country).
      DATA(lv_next)     = sy-tabix + 1.
      DATA(lv_currency) = COND string( WHEN ls_country-currency IS INITIAL
                                       THEN `(none)`
                                       ELSE ls_country-currency ).

      " Kiểu 1 (TPL_PARENT): sang cha mới thì thêm dòng cha, rồi mỗi con một dòng
      IF lt_parent_lines IS INITIAL OR lv_currency <> lv_parent.
        APPEND VALUE #( row_type = c_row_type-parent
                        currency = lv_currency ) TO lt_parent_lines.
        lv_parent = lv_currency.
        lv_no     = 0.
      ENDIF.
      lv_no = lv_no + 1.
      APPEND VALUE #( row_type     = c_row_type-child
                      no           = lv_no
                      country      = ls_country-country
                      country_name = ls_country-countryname
                      nationality  = ls_country-nationality ) TO lt_parent_lines.

      " Kiểu 2 (TPL_MERGE): không có dòng cha, giá trị của cha lặp lại trên mọi dòng con
      APPEND VALUE #( currency     = lv_currency
                      country      = ls_country-country
                      country_name = ls_country-countryname
                      nationality  = ls_country-nationality ) TO lt_merge_lines.

      IF line_exists( lt_countries[ lv_next ] )
         AND lt_countries[ lv_next ]-languageiso = ls_country-languageiso.
        CONTINUE.
      ENDIF.

      " Hết một ngôn ngữ: đóng hai sheet
      READ TABLE it_rows INTO DATA(ls_row) WITH KEY languageiso = ls_country-languageiso BINARY SEARCH.
      IF sy-subrc = 0.
        APPEND build_sheet( is_row        = ls_row
                            iv_sheet_name = |{ ls_row-languageiso } parent-child|
                            iv_template   = c_template-parent
                            it_lines      = lt_parent_lines ) TO rt_sheets.
        APPEND build_sheet( is_row        = ls_row
                            iv_sheet_name = |{ ls_row-languageiso } merge|
                            iv_template   = c_template-merge
                            it_lines      = lt_merge_lines ) TO rt_sheets.
      ENDIF.
      CLEAR: lt_parent_lines, lt_merge_lines.
    ENDLOOP.
  ENDMETHOD.


  METHOD build_sheet.
    rs_sheet = VALUE #( line_id        = zcl_attachment_line=>build_document_id( is_config = c_attachment
                                                                                 is_row    = is_row )
                        line_text      = |{ is_row-languageiso } - { is_row-languagename }|
                        sheet_name     = iv_sheet_name
                        template_sheet = iv_template
                        data           = NEW ty_sheet_data( language_iso  = is_row-languageiso
                                                            language_name = is_row-languagename
                                                            country_count = is_row-countrycount
                                                            lines         = it_lines ) ).
  ENDMETHOD.
ENDCLASS.
