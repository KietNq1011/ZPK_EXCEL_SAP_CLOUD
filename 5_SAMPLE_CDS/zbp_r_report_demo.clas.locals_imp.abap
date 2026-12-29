" App mẫu - handler của 2 nút, mỗi nút chỉ gọi một method của ZCL_REPORT_OUTPUT
" KietNT21/29.12.2026/Add
CLASS lhc_demo DEFINITION INHERITING FROM cl_abap_behavior_handler.

  PRIVATE SECTION.
    METHODS get_global_authorizations FOR GLOBAL AUTHORIZATION
      IMPORTING REQUEST requested_authorizations FOR demo RESULT result.

    METHODS read FOR READ
      IMPORTING keys FOR READ demo RESULT result.

    METHODS lock FOR LOCK
      IMPORTING keys FOR LOCK demo.

    METHODS attachfile FOR MODIFY
      IMPORTING keys FOR ACTION demo~attachfile RESULT result.

    METHODS sendmail FOR MODIFY
      IMPORTING keys FOR ACTION demo~sendmail.

ENDCLASS.


CLASS lhc_demo IMPLEMENTATION.

  METHOD get_global_authorizations.
    " App thật: AUTHORITY-CHECK theo từng nút
    result = VALUE #( %action-attachfile = if_abap_behv=>auth-allowed
                      %action-sendmail   = if_abap_behv=>auth-allowed ).
  ENDMETHOD.


  METHOD read.
    " Bắt buộc với BO unmanaged; danh sách do CDS view trả về
    RETURN.
  ENDMETHOD.


  METHOD lock.
    " BO chỉ đọc: không có gì để khóa
    RETURN.
  ENDMETHOD.


  METHOD attachfile.
    IF keys IS INITIAL.
      RETURN.
    ENDIF.
    DATA(lt_range) = VALUE zcl_report_demo_cds=>tt_language_range(
      FOR ls_selected IN keys ( sign = 'I' option = 'EQ' low = ls_selected-languageiso ) ).

    NEW zcl_report_output( NEW zcl_report_demo_cds( lt_range ) )->attach_to_lines(
      IMPORTING et_files = DATA(lt_files)
                ev_error = DATA(lv_error) ).
    IF lv_error IS NOT INITIAL.
      failed-demo = VALUE #( FOR ls_failed IN keys ( %tky = ls_failed-%tky ) ).
      APPEND VALUE #( %tky = keys[ 1 ]-%tky
                      %msg = new_message_with_text( severity = if_abap_behv_message=>severity-error
                                                    text     = lv_error ) ) TO reported-demo.
      RETURN.
    ENDIF.

    " Tệp chưa ghi DB (pha save mới ghi) nên lấy từ bộ nhớ để trả dòng về màn hình
    DATA(lt_rows) = zcl_report_demo_cds=>read_rows( lt_range ).
    zcl_attachment_line=>set_files( EXPORTING is_config = zcl_report_demo_cds=>c_attachment
                                              it_files  = lt_files
                                    CHANGING  ct_rows   = lt_rows ).
    LOOP AT keys INTO DATA(ls_key).
      READ TABLE lt_rows INTO DATA(ls_row) WITH KEY languageiso = ls_key-languageiso BINARY SEARCH.
      IF sy-subrc = 0.
        APPEND VALUE #( %tky   = ls_key-%tky
                        %param = CORRESPONDING #( ls_row ) ) TO result.
      ENDIF.
    ENDLOOP.
    APPEND VALUE #( %tky = keys[ 1 ]-%tky
                    %msg = new_message_with_text( severity = if_abap_behv_message=>severity-success
                                                  text     = |Đã gắn tệp lên { lines( lt_files ) } dòng| ) )
           TO reported-demo.
  ENDMETHOD.


  METHOD sendmail.
    IF keys IS INITIAL.
      RETURN.
    ENDIF.

    " Dựng tệp và đọc người nhận ngay để báo lỗi trên màn hình; bước gửi chạy ở bgPF sau commit
    NEW zcl_report_output( NEW zcl_report_demo_cds(
      VALUE #( FOR ls_selected IN keys
               ( sign = 'I' option = 'EQ' low = ls_selected-languageiso ) ) ) )->get_mail(
      IMPORTING es_mail  = DATA(ls_mail)
                ev_error = DATA(lv_error) ).
    IF lv_error IS NOT INITIAL.
      failed-demo = VALUE #( FOR ls_failed IN keys ( %tky = ls_failed-%tky ) ).
      APPEND VALUE #( %tky = keys[ 1 ]-%tky
                      %msg = new_message_with_text( severity = if_abap_behv_message=>severity-error
                                                    text     = lv_error ) ) TO reported-demo.
      RETURN.
    ENDIF.

    zcl_report_output=>queue_mail( ls_mail ).
    APPEND VALUE #( %tky = keys[ 1 ]-%tky
                    %msg = new_message_with_text(
                             severity = if_abap_behv_message=>severity-success
                             text     = |Đã đưa email vào hàng đợi, { lines( ls_mail-to_list ) } người nhận (To)| ) )
           TO reported-demo.
  ENDMETHOD.

ENDCLASS.


CLASS lsc_zr_report_demo DEFINITION INHERITING FROM cl_abap_behavior_saver.

  PROTECTED SECTION.
    METHODS finalize          REDEFINITION.
    METHODS check_before_save REDEFINITION.
    METHODS save              REDEFINITION.
    METHODS cleanup           REDEFINITION.
    METHODS cleanup_finalize  REDEFINITION.

ENDCLASS.


CLASS lsc_zr_report_demo IMPLEMENTATION.

  METHOD finalize.
    RETURN.
  ENDMETHOD.

  METHOD check_before_save.
    RETURN.
  ENDMETHOD.

  METHOD save.
    zcl_report_output=>send_queued( ).
  ENDMETHOD.

  METHOD cleanup.
    zcl_report_output=>clear_queue( ).
  ENDMETHOD.

  METHOD cleanup_finalize.
    zcl_report_output=>clear_queue( ).
  ENDMETHOD.

ENDCLASS.
