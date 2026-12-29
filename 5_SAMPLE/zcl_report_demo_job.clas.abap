"! App mẫu - Application Job gửi báo cáo theo lịch; F9 trong ADT = chạy thử, không gửi
"! KietNT21/29.12.2026/Add
CLASS zcl_report_demo_job DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    INTERFACES if_apj_dt_exec_object.
    INTERFACES if_apj_rt_exec_object.
    INTERFACES if_oo_adt_classrun.

  PROTECTED SECTION.
  PRIVATE SECTION.
    CONSTANTS c_param_language TYPE c LENGTH 8 VALUE 'S_LANG'.
ENDCLASS.



CLASS zcl_report_demo_job IMPLEMENTATION.


  METHOD if_apj_dt_exec_object~get_parameters.
    et_parameter_def = VALUE #( ( selname        = c_param_language
                                  kind           = if_apj_dt_exec_object=>select_option
                                  datatype       = 'C'
                                  length         = 2
                                  param_text     = 'Language'
                                  changeable_ind = abap_true ) ).
    " Mặc định trống = mọi ngôn ngữ
    CLEAR et_parameter_val.
  ENDMETHOD.


  METHOD if_apj_rt_exec_object~execute.
    DATA(lt_range) = VALUE zcl_report_demo=>tt_language_range(
      FOR ls_parameter IN it_parameters
      WHERE ( selname = c_param_language AND low IS NOT INITIAL )
      ( sign   = ls_parameter-sign
        option = ls_parameter-option
        low    = ls_parameter-low
        high   = ls_parameter-high ) ).

    DATA(lv_error) = NEW zcl_report_output( NEW zcl_report_demo( lt_range ) )->run_job( ).
    IF lv_error IS NOT INITIAL.
      RAISE EXCEPTION NEW cx_apj_rt_content( ).
    ENDIF.
  ENDMETHOD.


  METHOD if_oo_adt_classrun~main.
    " EN thôi cho nhanh; job thật chạy theo tham số
    DATA(lo_output) = NEW zcl_report_output( NEW zcl_report_demo(
                        VALUE #( ( sign = 'I' option = 'EQ' low = 'EN' ) ) ) ).
    out->write( lo_output->preview( ) ).
  ENDMETHOD.
ENDCLASS.
