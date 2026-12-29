"! Gửi email có tệp đính kèm - dùng chung
"! KietNT21/26.11.2026 - gói CL_BCS_MAIL_MESSAGE cho mọi app:
"! - get_recipients: người nhận của một kịch bản (app) trong bảng cấu hình chung ZTB_BC_EMLRCPT;
"! - check: kiểm tra trước (người nhận, tiêu đề, cỡ tệp) để báo lỗi ngay trên màn hình;
"! - send: gửi ngay. KHÔNG gọi trong LUW RAP (action, determination): RAP chặn send( );
"! - send_in_background: chuyển email sang bgPF, gửi sau commit. Gọi trong pha save của RAP
"!   (saver: save / save_modified) hoặc trước COMMIT WORK ở job / chương trình.
"! Người nhận bị cấu hình email của hệ thống chặn (not allowed) được bỏ ra, người khác vẫn nhận.
"! Nội dung (tiêu đề, thân thư) do app dựng.
CLASS zcl_email_sender DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    INTERFACES if_bgmc_op_single_tx_uncontr.

    TYPES tt_addresses TYPE STANDARD TABLE OF string WITH EMPTY KEY.

    TYPES:
      BEGIN OF ty_attachment,
        filename  TYPE string,
        mime_type TYPE string,
        content   TYPE xstring,
      END OF ty_attachment,
      tt_attachments TYPE STANDARD TABLE OF ty_attachment WITH EMPTY KEY.

    TYPES:
      BEGIN OF ty_mail,
        sender      TYPE string,       " trống = người gửi mặc định của hệ thống
        to_list     TYPE tt_addresses,
        cc_list     TYPE tt_addresses,
        bcc_list    TYPE tt_addresses,
        subject     TYPE string,
        body        TYPE string,
        body_type   TYPE string,       " trống = text/html
        attachments TYPE tt_attachments,
      END OF ty_mail.

    TYPES:
      BEGIN OF ty_result,
        ok          TYPE abap_boolean,
        status      TYPE string,       " S đã gửi, W chờ gửi, E lỗi
        message     TYPE string,
        not_allowed TYPE tt_addresses, " người nhận bị bỏ vì cấu hình email không cho phép
      END OF ty_result.

    TYPES:
      BEGIN OF ty_recipients,
        to_list  TYPE tt_addresses,
        cc_list  TYPE tt_addresses,
        bcc_list TYPE tt_addresses,
      END OF ty_recipients.

    "! Tổng cỡ tệp đính kèm tối đa (25 MB)
    CONSTANTS c_max_attachment_size TYPE i VALUE 26214400.
    " Loại người nhận trong ZTB_BC_EMLRCPT (trống = To)
    CONSTANTS c_rcpt_to  TYPE zde_email_rcpt_type VALUE 'TO'.
    CONSTANTS c_rcpt_cc  TYPE zde_email_rcpt_type VALUE 'CC'.
    CONSTANTS c_rcpt_bcc TYPE zde_email_rcpt_type VALUE 'BCC'.

    "! Dùng cho bgPF: is_mail đã chuẩn bị xong
    METHODS constructor
      IMPORTING is_mail TYPE ty_mail.

    "! Người nhận đang hiệu lực của kịch bản iv_scenario trong ZTB_BC_EMLRCPT, theo STT.
    "! Dòng có Giá trị lọc trống: dùng cho mọi lần gửi; có Giá trị lọc: chỉ dùng khi bằng iv_filter
    "! (vd tổ chức bán hàng, công ty - mỗi app tự quy ước). Đã chuẩn hóa, bỏ trùng giữa To / Cc / Bcc.
    CLASS-METHODS get_recipients
      IMPORTING iv_scenario          TYPE zde_email_scenario
                iv_filter            TYPE csequence OPTIONAL
      RETURNING VALUE(rs_recipients) TYPE ty_recipients.

    "! Mã tenant đang chạy (vd MY123456), để truyền vào iv_filter của get_recipients: người nhận
    "! khai riêng cho từng hệ thống DEV / TEST / PRD. Trống = không xác định được
    CLASS-METHODS get_system_filter
      RETURNING VALUE(rv_filter) TYPE string.

    "! Chữ thường, bỏ khoảng trắng, bỏ địa chỉ trống / không có @ / trùng / có trong it_exclude
    CLASS-METHODS normalize_addresses
      IMPORTING it_addresses        TYPE tt_addresses
                it_exclude          TYPE tt_addresses OPTIONAL
      RETURNING VALUE(rt_addresses) TYPE tt_addresses.

    "! Lỗi khiến email không gửi được (trống = hợp lệ)
    CLASS-METHODS check
      IMPORTING is_mail         TYPE ty_mail
      RETURNING VALUE(rv_error) TYPE string.

    "! Gửi ngay (đồng bộ); không gọi trong LUW RAP
    CLASS-METHODS send
      IMPORTING is_mail          TYPE ty_mail
      RETURNING VALUE(rs_result) TYPE ty_result.

    "! Chuyển email sang bgPF; trả lỗi kiểm tra / lỗi tạo tiến trình (trống = đã đưa vào hàng đợi)
    CLASS-METHODS send_in_background
      IMPORTING is_mail         TYPE ty_mail
                iv_process_name TYPE csequence DEFAULT `Send mail`
      RETURNING VALUE(rv_error) TYPE string.

  PROTECTED SECTION.
  PRIVATE SECTION.
    "! Số vòng tối đa bỏ người nhận bị chặn rồi kiểm tra lại
    CONSTANTS c_max_check_rounds TYPE i VALUE 10.

    DATA ms_mail TYPE ty_mail.

    "! To / Cc / Bcc đã chuẩn hóa, một địa chỉ chỉ nhận một lần (To trước, rồi Cc, rồi Bcc)
    CLASS-METHODS normalize_mail
      IMPORTING is_mail        TYPE ty_mail
      RETURNING VALUE(rs_mail) TYPE ty_mail.

    CLASS-METHODS compose
      IMPORTING is_mail           TYPE ty_mail
      RETURNING VALUE(ro_message) TYPE REF TO cl_bcs_mail_message
      RAISING   cx_bcs_mail.

    "! Địa chỉ bị cấu hình email chặn (not allowed); lỗi kiểm tra khác trả ở ev_error
    CLASS-METHODS find_not_allowed
      IMPORTING io_message     TYPE REF TO cl_bcs_mail_message
                is_mail        TYPE ty_mail
      EXPORTING et_not_allowed TYPE tt_addresses
                ev_error       TYPE string
      RAISING   cx_bcs_mail.

ENDCLASS.



CLASS zcl_email_sender IMPLEMENTATION.


  METHOD constructor.
    ms_mail = is_mail.
  ENDMETHOD.


  METHOD if_bgmc_op_single_tx_uncontr~execute.
    " Chạy sau commit của người gọi, ngoài LUW RAP -> send( ) được phép
    DATA(ls_result) = send( ms_mail ).
    IF ls_result-ok = abap_true.
      COMMIT WORK.
    ELSE.
      " Tiến trình bgPF báo lỗi (xem app giám sát bgPF); không tự gửi lại
      RAISE EXCEPTION NEW cx_bgmc_operation( ).
    ENDIF.
  ENDMETHOD.


  METHOD get_recipients.
    DATA lt_to  TYPE tt_addresses.
    DATA lt_cc  TYPE tt_addresses.
    DATA lt_bcc TYPE tt_addresses.

    DATA(lv_filter) = to_upper( condense( CONV string( iv_filter ) ) ).

    SELECT FROM ztb_bc_emlrcpt
      FIELDS email, rcpt_type, filter_value
      WHERE scenario = @iv_scenario
        AND active   = @abap_true
      ORDER BY seq_no
      INTO TABLE @DATA(lt_rows).

    LOOP AT lt_rows INTO DATA(ls_row).
      " So Giá trị lọc không phân biệt hoa thường
      DATA(lv_row_filter) = to_upper( condense( CONV string( ls_row-filter_value ) ) ).
      IF lv_row_filter IS NOT INITIAL AND lv_row_filter <> lv_filter.
        CONTINUE.
      ENDIF.
      CASE ls_row-rcpt_type.
        WHEN c_rcpt_cc.
          APPEND CONV string( ls_row-email ) TO lt_cc.
        WHEN c_rcpt_bcc.
          APPEND CONV string( ls_row-email ) TO lt_bcc.
        WHEN OTHERS.
          APPEND CONV string( ls_row-email ) TO lt_to.
      ENDCASE.
    ENDLOOP.

    rs_recipients-to_list  = normalize_addresses( lt_to ).
    rs_recipients-cc_list  = normalize_addresses( it_addresses = lt_cc
                                                  it_exclude   = rs_recipients-to_list ).
    rs_recipients-bcc_list = normalize_addresses( it_addresses = lt_bcc
                                                  it_exclude   = VALUE #( BASE rs_recipients-to_list
                                                                          ( LINES OF rs_recipients-cc_list ) ) ).
  ENDMETHOD.


  METHOD get_system_filter.
    " KietNT21/29.12.2026/Fix - bản core không khai cứng tenant của dự án nào: Giá trị lọc trong
    " bảng người nhận = mã tenant (chữ đầu của địa chỉ hệ thống). Dòng để trống = mọi hệ thống
    TRY.
        DATA(lv_host) = xco_cp=>current->tenant( )->get_url( xco_cp_tenant=>url_type->ui )->get_host( ).
      CATCH cx_root.
        RETURN.
    ENDTRY.

    rv_filter = to_upper( segment( val = lv_host sep = `.` index = 1 ) ).
  ENDMETHOD.


  METHOD normalize_addresses.
    LOOP AT it_addresses INTO DATA(lv_address).
      DATA(lv_email) = to_lower( replace( val = lv_address pcre = `\s` with = `` occ = 0 ) ).
      IF lv_email IS INITIAL OR find( val = lv_email sub = `@` ) <= 0 OR
         line_exists( rt_addresses[ table_line = lv_email ] ) OR
         line_exists( it_exclude[ table_line = lv_email ] ).
        CONTINUE.
      ENDIF.
      APPEND lv_email TO rt_addresses.
    ENDLOOP.
  ENDMETHOD.


  METHOD check.
    DATA(ls_mail) = normalize_mail( is_mail ).

    IF ls_mail-to_list IS INITIAL.
      rv_error = `Chưa có người nhận (To) hợp lệ`.
      RETURN.
    ENDIF.
    IF ls_mail-subject IS INITIAL.
      rv_error = `Email chưa có tiêu đề`.
      RETURN.
    ENDIF.

    DATA(lv_size) = 0.
    LOOP AT ls_mail-attachments INTO DATA(ls_attachment).
      IF ls_attachment-filename IS INITIAL.
        rv_error = `Tệp đính kèm chưa có tên`.
        RETURN.
      ENDIF.
      lv_size = lv_size + xstrlen( ls_attachment-content ).
    ENDLOOP.
    IF lv_size > c_max_attachment_size.
      rv_error = |Tệp đính kèm { lv_size DIV 1048576 } MB vượt giới hạn { c_max_attachment_size DIV 1048576 } MB|.
    ENDIF.
  ENDMETHOD.


  METHOD send.
    DATA lo_message TYPE REF TO cl_bcs_mail_message.

    rs_result-status = `E`.
    rs_result-message = check( is_mail ).
    IF rs_result-message IS NOT INITIAL.
      RETURN.
    ENDIF.
    DATA(ls_mail) = normalize_mail( is_mail ).

    TRY.
        " Kiểm tra trước khi gửi: bỏ người nhận bị chặn, dựng lại email (không xóa được người nhận)
        DO c_max_check_rounds TIMES.
          lo_message = compose( ls_mail ).
          find_not_allowed( EXPORTING io_message     = lo_message
                                      is_mail        = ls_mail
                            IMPORTING et_not_allowed = DATA(lt_not_allowed)
                                      ev_error       = rs_result-message ).
          IF rs_result-message IS NOT INITIAL.
            RETURN.
          ENDIF.
          IF lt_not_allowed IS INITIAL.
            EXIT.
          ENDIF.
          APPEND LINES OF lt_not_allowed TO rs_result-not_allowed.
          ls_mail-to_list  = normalize_addresses( it_addresses = ls_mail-to_list  it_exclude = lt_not_allowed ).
          ls_mail-cc_list  = normalize_addresses( it_addresses = ls_mail-cc_list  it_exclude = lt_not_allowed ).
          ls_mail-bcc_list = normalize_addresses( it_addresses = ls_mail-bcc_list it_exclude = lt_not_allowed ).
          IF ls_mail-to_list IS INITIAL.
            rs_result-message = |Không còn người nhận (To) được phép: | &&
                                |{ concat_lines_of( table = rs_result-not_allowed sep = `; ` ) } bị chặn|.
            RETURN.
          ENDIF.
        ENDDO.

        " S = đã gửi, W = đang chờ gửi, E = lỗi
        lo_message->send( IMPORTING ev_mail_status = DATA(lv_mail_status) ).
        rs_result-status = lv_mail_status.
        IF lv_mail_status = 'S' OR lv_mail_status = 'W'.
          rs_result-ok = abap_true.
          CLEAR rs_result-message.
        ELSE.
          rs_result-message = |Gửi email lỗi, trạng thái { lv_mail_status }|.
        ENDIF.
      CATCH cx_bcs_mail INTO DATA(lx_mail).
        rs_result-status  = `E`.
        rs_result-message = lx_mail->get_text( ).
    ENDTRY.
  ENDMETHOD.


  METHOD send_in_background.
    rv_error = check( is_mail ).
    IF rv_error IS NOT INITIAL.
      RETURN.
    ENDIF.

    TRY.
        DATA(lo_process) = cl_bgmc_process_factory=>get_default( )->create( ).
        lo_process->set_name( CONV #( iv_process_name ) ).
        lo_process->set_operation_tx_uncontrolled( NEW zcl_email_sender( normalize_mail( is_mail ) ) ).
        lo_process->save_for_execution( ).
      CATCH cx_bgmc INTO DATA(lx_bgmc).
        rv_error = lx_bgmc->get_text( ).
    ENDTRY.
  ENDMETHOD.


  METHOD normalize_mail.
    rs_mail          = is_mail.
    rs_mail-to_list  = normalize_addresses( is_mail-to_list ).
    rs_mail-cc_list  = normalize_addresses( it_addresses = is_mail-cc_list
                                            it_exclude   = rs_mail-to_list ).
    rs_mail-bcc_list = normalize_addresses( it_addresses = is_mail-bcc_list
                                            it_exclude   = VALUE #( BASE rs_mail-to_list
                                                                    ( LINES OF rs_mail-cc_list ) ) ).
    IF rs_mail-body_type IS INITIAL.
      rs_mail-body_type = `text/html`.
    ENDIF.
  ENDMETHOD.


  METHOD compose.
    ro_message = cl_bcs_mail_message=>create_instance( ).

    IF is_mail-sender IS NOT INITIAL.
      ro_message->set_sender( CONV #( is_mail-sender ) ).
    ENDIF.
    LOOP AT is_mail-to_list INTO DATA(lv_to).
      ro_message->add_recipient( iv_address = CONV #( lv_to ) ).
    ENDLOOP.
    LOOP AT is_mail-cc_list INTO DATA(lv_cc).
      ro_message->add_recipient( iv_address = CONV #( lv_cc )
                                 iv_copy    = cl_bcs_mail_message=>cc ).
    ENDLOOP.
    LOOP AT is_mail-bcc_list INTO DATA(lv_bcc).
      ro_message->add_recipient( iv_address = CONV #( lv_bcc )
                                 iv_copy    = cl_bcs_mail_message=>bcc ).
    ENDLOOP.

    ro_message->set_subject( CONV #( is_mail-subject ) ).
    ro_message->set_main( cl_bcs_mail_textpart=>create_instance( iv_content      = is_mail-body
                                                                 iv_content_type = CONV #( is_mail-body_type ) ) ).
    LOOP AT is_mail-attachments INTO DATA(ls_attachment).
      ro_message->add_attachment( cl_bcs_mail_binarypart=>create_instance(
                                    iv_content      = ls_attachment-content
                                    iv_content_type = CONV #( ls_attachment-mime_type )
                                    iv_filename     = ls_attachment-filename ) ).
    ENDLOOP.
  ENDMETHOD.


  METHOD find_not_allowed.
    DATA lt_exceptions TYPE cl_bcs_mail_message=>tyt_exceptions.

    CLEAR: et_not_allowed, ev_error.
    io_message->check( IMPORTING et_exceptions = lt_exceptions ).

    DATA(lt_addresses) = VALUE tt_addresses( ( LINES OF is_mail-to_list )
                                             ( LINES OF is_mail-cc_list )
                                             ( LINES OF is_mail-bcc_list ) ).
    LOOP AT lt_exceptions INTO DATA(ls_exception).
      DATA(lv_text) = ls_exception-exception->get_text( ).

      DATA(lv_matched) = abap_false.
      IF find( val = lv_text sub = `Recipient` case = abap_false ) >= 0 AND
         find( val = lv_text sub = `not allowed` case = abap_false ) >= 0.
        LOOP AT lt_addresses INTO DATA(lv_address).
          IF find( val = lv_text sub = lv_address case = abap_false ) >= 0.
            lv_matched = abap_true.
            IF NOT line_exists( et_not_allowed[ table_line = lv_address ] ).
              APPEND lv_address TO et_not_allowed.
            ENDIF.
          ENDIF.
        ENDLOOP.
      ENDIF.
      IF lv_matched = abap_false AND ev_error IS INITIAL.
        ev_error = lv_text.
      ENDIF.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.
