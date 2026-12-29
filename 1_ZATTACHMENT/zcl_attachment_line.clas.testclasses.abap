" Kiểm phần tự tính của ZCL_ATTACHMENT_LINE: không đọc DB, không EML
CLASS ltc_attachment_line DEFINITION FINAL FOR TESTING
  DURATION SHORT
  RISK LEVEL HARMLESS.

  PRIVATE SECTION.
    TYPES:
      BEGIN OF ty_row,
        company    TYPE c LENGTH 4,
        document   TYPE string,
        attachment TYPE xstring,
        filename   TYPE string,
        mimetype   TYPE string,
      END OF ty_row,
      tt_rows TYPE STANDARD TABLE OF ty_row WITH EMPTY KEY.

    CONSTANTS:
      BEGIN OF c_config,
        module_object TYPE zde_module_object VALUE 'TEST',
        app_id        TYPE zde_app_id VALUE 'UNIT_TEST',
        key_fields    TYPE string VALUE `company, document`,
      END OF c_config.

    METHODS keys_joined_into_id       FOR TESTING.
    METHODS unknown_key_gives_no_id   FOR TESTING.
    METHODS too_long_key_gives_no_id  FOR TESTING.
    METHODS files_go_to_matching_rows FOR TESTING.
    METHODS replace_needs_files       FOR TESTING.
ENDCLASS.


CLASS ltc_attachment_line IMPLEMENTATION.

  METHOD keys_joined_into_id.
    DATA(ls_row) = VALUE ty_row( company = '1000' document = `D1` ).
    cl_abap_unit_assert=>assert_equals( act = zcl_attachment_line=>build_document_id( is_config = c_config
                                                                                      is_row    = ls_row )
                                        exp = '1000|D1' ).
  ENDMETHOD.

  METHOD unknown_key_gives_no_id.
    DATA(ls_row)    = VALUE ty_row( company = '1000' ).
    DATA(ls_config) = VALUE zcl_attachment_line=>ty_config( BASE c_config key_fields = `COMPANY,NOT_THERE` ).
    cl_abap_unit_assert=>assert_initial( zcl_attachment_line=>build_document_id( is_config = ls_config
                                                                                 is_row    = ls_row ) ).
  ENDMETHOD.

  METHOD too_long_key_gives_no_id.
    " Không cắt bớt: cắt là hai dòng khác nhau dùng chung một tệp
    DATA(ls_row) = VALUE ty_row( company = '1000' document = repeat( val = `X` occ = 46 ) ).
    cl_abap_unit_assert=>assert_initial( zcl_attachment_line=>build_document_id( is_config = c_config
                                                                                 is_row    = ls_row ) ).
  ENDMETHOD.

  METHOD files_go_to_matching_rows.
    DATA(lt_rows)  = VALUE tt_rows( ( company = '1000' document = `D1` )
                                    ( company = '1000' document = `D2` ) ).
    DATA(lt_files) = VALUE zcl_attachment_line=>tt_files( ( document_id = '1000|D2' filename = 'd2.xlsx'
                                                            content = '0102' mimetype = 'x/y' ) ).
    zcl_attachment_line=>set_files( EXPORTING is_config = c_config
                                              it_files  = lt_files
                                    CHANGING  ct_rows   = lt_rows ).
    cl_abap_unit_assert=>assert_initial( lt_rows[ 1 ]-filename ).
    cl_abap_unit_assert=>assert_equals( act = lt_rows[ 2 ]-filename   exp = `d2.xlsx` ).
    cl_abap_unit_assert=>assert_equals( act = lt_rows[ 2 ]-attachment exp = CONV xstring( '0102' ) ).
  ENDMETHOD.

  METHOD replace_needs_files.
    cl_abap_unit_assert=>assert_not_initial( zcl_attachment_line=>replace( is_config = c_config
                                                                           it_files  = VALUE #( ) ) ).
  ENDMETHOD.

ENDCLASS.
