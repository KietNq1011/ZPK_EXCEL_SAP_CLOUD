" Kiểm phần tự tính của ZCL_REPORT_OUTPUT: không đọc DB, không gửi mail, không lưu tệp
CLASS ltd_source DEFINITION FINAL FOR TESTING.
  PUBLIC SECTION.
    INTERFACES zif_report_output.
    DATA mt_sheets TYPE zif_report_output=>tt_sheets.
    DATA mv_reads  TYPE i.
ENDCLASS.

CLASS ltd_source IMPLEMENTATION.
  METHOD zif_report_output~get_config.
    rs_config = VALUE #( excel_id = 'UNIT_TEST' file_prefix = `Report` title = `A & B` ).
  ENDMETHOD.

  METHOD zif_report_output~get_sheets.
    mv_reads  = mv_reads + 1.
    rt_sheets = mt_sheets.
  ENDMETHOD.
ENDCLASS.


CLASS ltc_report_output DEFINITION FINAL FOR TESTING
  DURATION SHORT
  RISK LEVEL HARMLESS.

  PRIVATE SECTION.
    DATA mo_source TYPE REF TO ltd_source.
    DATA mo_cut    TYPE REF TO zcl_report_output.

    METHODS setup.
    METHODS no_data_is_reported          FOR TESTING.
    METHODS source_is_read_once          FOR TESTING.
    METHODS file_name_has_no_bad_chars   FOR TESTING.
    METHODS body_escapes_and_lists_once  FOR TESTING.
ENDCLASS.

CLASS zcl_report_output DEFINITION LOCAL FRIENDS ltc_report_output.

CLASS ltc_report_output IMPLEMENTATION.

  METHOD setup.
    mo_source = NEW #( ).
    mo_cut    = NEW #( mo_source ).
  ENDMETHOD.

  METHOD no_data_is_reported.
    DATA(ls_file) = mo_cut->get_file( ).
    cl_abap_unit_assert=>assert_not_initial( ls_file-error ).
    cl_abap_unit_assert=>assert_initial( ls_file-content ).
  ENDMETHOD.

  METHOD source_is_read_once.
    " Kể cả khi không có dữ liệu; nhánh này dừng trước khi đọc template
    mo_cut->get_file( ).
    mo_cut->get_file( ).
    cl_abap_unit_assert=>assert_equals( act = mo_source->mv_reads exp = 1 ).
  ENDMETHOD.

  METHOD file_name_has_no_bad_chars.
    DATA(lv_name) = mo_cut->build_file_name( `1000|A/B` ).
    cl_abap_unit_assert=>assert_equals( act = lv_name
                                        exp = |Report_1000_A_B_{ mo_cut->get_today( ) }.xlsx| ).
  ENDMETHOD.

  METHOD body_escapes_and_lists_once.
    mo_source->mt_sheets = VALUE #( ( line_text = `<X>` ) ( line_text = `<X>` ) ( line_text = `Y` ) ).
    DATA(lv_body) = mo_cut->build_body( `f.xlsx` ).
    cl_abap_unit_assert=>assert_equals( act = count( val = lv_body sub = `<li>` ) exp = 2 ).
    cl_abap_unit_assert=>assert_true( xsdbool( find( val = lv_body sub = `<li>&lt;X&gt;</li>` ) >= 0 ) ).
    cl_abap_unit_assert=>assert_true( xsdbool( find( val = lv_body sub = `A &amp; B` ) >= 0 ) ).
  ENDMETHOD.

ENDCLASS.
