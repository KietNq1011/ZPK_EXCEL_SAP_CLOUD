"! Xuất một báo cáo ra nhiều kênh từ cùng một nguồn dữ liệu (ZIF_REPORT_OUTPUT) - dùng chung mọi app
"! KietNT21/29.12.2026/Add
"! App tạo đối tượng rồi gọi đúng một method cho mỗi kênh:
"!   DATA(lo_output) = NEW zcl_report_output( NEW zcl_lop_cua_app( ... ) ).
"! - action gắn tệp lên dòng của List Report: attach_to_lines
"! - action gửi mail: get_mail -> queue_mail; saver gọi send_queued (save) và clear_queue (cleanup)
"! - Application Job: run_job; chạy thử bằng F9: preview
"! - cần tệp để làm việc khác (lưu, gửi qua API): get_file
CLASS zcl_report_output DEFINITION
  PUBLIC
  FINAL
  CREATE PUBLIC.

  PUBLIC SECTION.
    METHODS constructor
      IMPORTING io_source TYPE REF TO zif_report_output.

    "! Một tệp .xlsx chứa mọi sheet; rs_file-error khác rỗng = không dựng được
    METHODS get_file
      RETURNING VALUE(rs_file) TYPE zcl_ex_lib_xlsx=>ty_file.

    "! Mỗi dòng (line_id) một tệp riêng, thay tệp cũ trên dòng đó. KHÔNG commit.
    "! Một tệp dựng lỗi thì không lưu tệp nào, tệp cũ của mọi dòng giữ nguyên.
    "! et_files: đưa vào zcl_attachment_line=>set_files để trả dòng có tệp mới về màn hình
    METHODS attach_to_lines
      EXPORTING et_files TYPE zcl_attachment_line=>tt_files
                ev_error TYPE string.

    "! Email báo cáo đã dựng xong (người nhận, tiêu đề, thân thư, tệp); ev_error khác rỗng = không gửi được
    METHODS get_mail
      EXPORTING es_mail  TYPE zcl_email_sender=>ty_mail
                ev_error TYPE string.

    "! Toàn bộ việc của một lần chạy job: gửi mail, ghi log, báo lỗi cho quản trị, COMMIT WORK.
    "! Không có dữ liệu -> chỉ ghi log, không tính là lỗi.
    "! rv_error khác rỗng -> job nên RAISE cx_apj_rt_content để hiện lỗi trên app Application Jobs
    METHODS run_job
      RETURNING VALUE(rv_error) TYPE string.

    "! Chạy thử: dựng email như job rồi mô tả bằng chữ, KHÔNG gửi (dùng trong if_oo_adt_classrun~main)
    METHODS preview
      RETURNING VALUE(rt_lines) TYPE string_table.

    "! Giữ email tới pha save của RAP (action không được gửi mail trực tiếp)
    CLASS-METHODS queue_mail
      IMPORTING is_mail TYPE zcl_email_sender=>ty_mail.

    "! Gọi trong method save của saver: giao email đang giữ cho bgPF, gửi sau commit.
    "! rv_error: lỗi đầu tiên khi tạo tiến trình; pha save không đưa lên màn hình được
    CLASS-METHODS send_queued
      RETURNING VALUE(rv_error) TYPE string.

    "! Gọi trong cleanup và cleanup_finalize của saver: bỏ email chưa giao
    CLASS-METHODS clear_queue.

  PROTECTED SECTION.
  PRIVATE SECTION.
    CONSTANTS c_no_data         TYPE string VALUE `Không có dữ liệu để xuất`.
    CONSTANTS c_max_log_text    TYPE i VALUE 200.
    CONSTANTS c_forbidden_chars TYPE string VALUE `[\\/:*?"<>|]`.

    CLASS-DATA gt_mails TYPE STANDARD TABLE OF zcl_email_sender=>ty_mail WITH EMPTY KEY.

    DATA mo_source TYPE REF TO zif_report_output.
    DATA ms_config TYPE zif_report_output=>ty_config.
    DATA mt_sheets TYPE zif_report_output=>tt_sheets.
    DATA mv_loaded TYPE abap_boolean.
    DATA mo_log    TYPE REF TO if_bali_log.

    "! Dữ liệu của app, đọc một lần cho cả đối tượng
    METHODS get_sheets
      RETURNING VALUE(rt_sheets) TYPE zif_report_output=>tt_sheets.

    METHODS create_file
      IMPORTING it_sheets      TYPE zif_report_output=>tt_sheets
                iv_line_id     TYPE csequence OPTIONAL
      RETURNING VALUE(rs_file) TYPE zcl_ex_lib_xlsx=>ty_file.

    "! file_prefix + _ + mã dòng (nếu có) + _YYYYMMDD.xlsx, bỏ ký tự Windows không cho phép
    METHODS build_file_name
      IMPORTING iv_line_id          TYPE csequence OPTIONAL
      RETURNING VALUE(rv_file_name) TYPE string.

    "! Ngày hiện tại theo múi giờ người dùng (get_system_date là ngày UTC, lệch 7 giờ với Việt Nam)
    METHODS get_today
      RETURNING VALUE(rv_date) TYPE d.

    "! Người nhận của kịch bản trên hệ thống đang chạy
    METHODS set_recipients
      IMPORTING iv_scenario TYPE zde_email_scenario
      EXPORTING ev_error    TYPE string
      CHANGING  cs_mail     TYPE zcl_email_sender=>ty_mail.

    METHODS build_body
      IMPORTING iv_filename    TYPE string
      RETURNING VALUE(rv_body) TYPE string.

    METHODS get_admin_alert
      IMPORTING iv_error TYPE string
      EXPORTING es_mail  TYPE zcl_email_sender=>ty_mail
                ev_error TYPE string.

    "! Gửi báo cáo của job; lỗi đã được ghi log
    METHODS send_report
      RETURNING VALUE(rv_error) TYPE string.

    METHODS notify_admin
      IMPORTING iv_error TYPE string.

    METHODS open_log.

    METHODS add_log
      IMPORTING iv_severity TYPE if_bali_constants=>ty_severity
                iv_text     TYPE csequence.

    METHODS save_log.

    CLASS-METHODS html
      IMPORTING iv_text        TYPE csequence
      RETURNING VALUE(rv_html) TYPE string.

ENDCLASS.



CLASS zcl_report_output IMPLEMENTATION.


  METHOD constructor.
    mo_source = io_source.
    ms_config = io_source->get_config( ).
  ENDMETHOD.


  METHOD get_file.
    rs_file = create_file( get_sheets( ) ).
  ENDMETHOD.


  METHOD attach_to_lines.
    DATA lt_line_sheets TYPE zif_report_output=>tt_sheets.

    CLEAR: et_files, ev_error.

    DATA(lt_sheets) = get_sheets( ).
    IF lt_sheets IS INITIAL.
      ev_error = c_no_data.
      RETURN.
    ENDIF.

    " Các sheet cùng dòng vào chung một tệp, giữ thứ tự sheet của app
    SORT lt_sheets STABLE BY line_id.
    LOOP AT lt_sheets INTO DATA(ls_sheet).
      DATA(lv_next) = sy-tabix + 1.
      APPEND ls_sheet TO lt_line_sheets.
      " Sheet kế tiếp vẫn của dòng này: gom tiếp
      IF line_exists( lt_sheets[ lv_next ] ) AND lt_sheets[ lv_next ]-line_id = ls_sheet-line_id.
        CONTINUE.
      ENDIF.

      DATA(ls_file) = create_file( it_sheets  = lt_line_sheets
                                   iv_line_id = ls_sheet-line_id ).
      IF ls_file-error IS NOT INITIAL.
        CLEAR et_files.
        ev_error = |{ ls_sheet-line_id }: { ls_file-error }|.
        RETURN.
      ENDIF.
      APPEND VALUE #( document_id = ls_sheet-line_id
                      content     = ls_file-content
                      filename    = ls_file-filename
                      mimetype    = ls_file-mime_type ) TO et_files.
      CLEAR lt_line_sheets.
    ENDLOOP.

    ev_error = zcl_attachment_line=>replace( is_config = ms_config-attachment
                                             it_files  = et_files ).
    IF ev_error IS NOT INITIAL.
      CLEAR et_files.
    ENDIF.
  ENDMETHOD.


  METHOD get_mail.
    CLEAR: es_mail, ev_error.

    " Người nhận trước: chưa khai báo thì báo ngay, không mất công dựng tệp
    set_recipients( EXPORTING iv_scenario = ms_config-mail_scenario
                    IMPORTING ev_error    = ev_error
                    CHANGING  cs_mail     = es_mail ).
    IF ev_error IS NOT INITIAL.
      RETURN.
    ENDIF.

    IF get_sheets( ) IS INITIAL.
      ev_error = c_no_data.
      RETURN.
    ENDIF.

    DATA(ls_file) = get_file( ).
    IF ls_file-error IS NOT INITIAL.
      ev_error = ls_file-error.
      RETURN.
    ENDIF.

    es_mail-subject     = |{ ms_config-title } - { get_today( ) DATE = USER }|.
    es_mail-body        = build_body( ls_file-filename ).
    es_mail-attachments = VALUE #( ( filename  = ls_file-filename
                                     mime_type = ls_file-mime_type
                                     content   = ls_file-content ) ).
    mo_source->adjust_mail( CHANGING cs_mail = es_mail ).

    " Kiểm trước (người nhận, tiêu đề, cỡ tệp) để báo lỗi ngay trên màn hình
    ev_error = zcl_email_sender=>check( es_mail ).
  ENDMETHOD.


  METHOD run_job.
    open_log( ).
    rv_error = send_report( ).
    IF rv_error IS NOT INITIAL.
      notify_admin( rv_error ).
    ENDIF.
    save_log( ).
    COMMIT WORK.
  ENDMETHOD.


  METHOD preview.
    IF get_sheets( ) IS INITIAL.
      APPEND |{ c_no_data }, job sẽ không gửi email| TO rt_lines.
      RETURN.
    ENDIF.

    get_mail( IMPORTING es_mail  = DATA(ls_mail)
                        ev_error = DATA(lv_error) ).
    IF lv_error IS NOT INITIAL.
      APPEND |Lỗi     : { lv_error }| TO rt_lines.
      RETURN.
    ENDIF.

    LOOP AT ls_mail-attachments INTO DATA(ls_attachment).
      APPEND |Tệp     : { ls_attachment-filename } ({ xstrlen( ls_attachment-content ) } byte)| TO rt_lines.
    ENDLOOP.
    APPEND |Tiêu đề : { ls_mail-subject }| TO rt_lines.
    APPEND |To      : { concat_lines_of( table = ls_mail-to_list sep = `; ` ) }| TO rt_lines.
    APPEND |Cc      : { concat_lines_of( table = ls_mail-cc_list sep = `; ` ) }| TO rt_lines.
    APPEND |Bcc     : { concat_lines_of( table = ls_mail-bcc_list sep = `; ` ) }| TO rt_lines.

    get_admin_alert( EXPORTING iv_error = `Chạy thử`
                     IMPORTING es_mail  = DATA(ls_alert)
                               ev_error = lv_error ).
    APPEND COND #( WHEN lv_error IS INITIAL
                   THEN |Báo lỗi : { concat_lines_of( table = ls_alert-to_list sep = `; ` ) }|
                   ELSE |Báo lỗi : { lv_error }| ) TO rt_lines.
  ENDMETHOD.


  METHOD queue_mail.
    APPEND is_mail TO gt_mails.
  ENDMETHOD.


  METHOD send_queued.
    " Mỗi email một tiến trình bgPF, chạy sau commit
    LOOP AT gt_mails INTO DATA(ls_mail).
      DATA(lv_error) = zcl_email_sender=>send_in_background( is_mail         = ls_mail
                                                             iv_process_name = `Send report mail` ).
      IF rv_error IS INITIAL.
        rv_error = lv_error.
      ENDIF.
    ENDLOOP.
    clear_queue( ).
  ENDMETHOD.


  METHOD clear_queue.
    CLEAR gt_mails.
  ENDMETHOD.


  METHOD get_sheets.
    IF mv_loaded = abap_false.
      mt_sheets = mo_source->get_sheets( ).
      mv_loaded = abap_true.
    ENDIF.
    rt_sheets = mt_sheets.
  ENDMETHOD.


  METHOD create_file.
    " Tên sheet trùng, trống hoặc có ký tự cấm do bộ dựng tệp chuẩn hóa
    rs_file = zcl_ex_lib_xlsx=>create_file( iv_excel_id = ms_config-excel_id
                                            it_sheets   = CORRESPONDING #( it_sheets )
                                            iv_filename = build_file_name( iv_line_id ) ).
  ENDMETHOD.


  METHOD build_file_name.
    DATA(lv_name) = COND string( WHEN iv_line_id IS INITIAL
                                 THEN ms_config-file_prefix
                                 ELSE |{ ms_config-file_prefix }_{ iv_line_id }| ).
    rv_file_name = replace( val  = |{ lv_name }_{ get_today( ) }.xlsx|
                            pcre = c_forbidden_chars
                            with = `_`
                            occ  = 0 ).
  ENDMETHOD.


  METHOD get_today.
    TRY.
        DATA(lv_time_zone) = cl_abap_context_info=>get_user_time_zone( ).
        DATA(lv_now)       = utclong_current( ).
        CONVERT UTCLONG lv_now TIME ZONE lv_time_zone INTO DATE rv_date.
      CATCH cx_abap_context_info_error.
        CLEAR rv_date.
    ENDTRY.

    IF rv_date IS INITIAL.
      rv_date = cl_abap_context_info=>get_system_date( ).
    ENDIF.
  ENDMETHOD.


  METHOD set_recipients.
    CLEAR ev_error.

    " Bảng người nhận đi theo transport nên mỗi hệ thống chỉ lấy dòng của mình và dòng không lọc
    DATA(lv_system)     = zcl_email_sender=>get_system_filter( ).
    DATA(ls_recipients) = zcl_email_sender=>get_recipients( iv_scenario = iv_scenario
                                                            iv_filter   = lv_system ).
    cs_mail-to_list  = ls_recipients-to_list.
    cs_mail-cc_list  = ls_recipients-cc_list.
    cs_mail-bcc_list = ls_recipients-bcc_list.
    IF cs_mail-to_list IS INITIAL.
      ev_error = |Chưa khai báo người nhận (To) cho kịch bản { iv_scenario }, | &&
                 |hệ thống { lv_system } trong bảng cấu hình email|.
    ENDIF.
  ENDMETHOD.


  METHOD build_body.
    DATA lt_texts TYPE string_table.

    " Một dòng nhiều sheet chỉ liệt kê một lần
    LOOP AT get_sheets( ) INTO DATA(ls_sheet) WHERE line_text IS NOT INITIAL.
      IF NOT line_exists( lt_texts[ table_line = ls_sheet-line_text ] ).
        APPEND ls_sheet-line_text TO lt_texts.
      ENDIF.
    ENDLOOP.
    DATA(lv_list) = REDUCE string( INIT lv_items = ``
                                   FOR lv_text IN lt_texts
                                   NEXT lv_items = |{ lv_items }<li>{ html( lv_text ) }</li>| ).

    rv_body = |<div style="font-family:Arial;font-size:10.5pt">| &&
              |<p>Kính gửi Anh/Chị,</p>| &&
              |<p>Hệ thống SAP gửi báo cáo <b>{ html( ms_config-title ) }</b> | &&
              |ngày { get_today( ) DATE = USER } (tệp đính kèm { html( iv_filename ) }).</p>| &&
              COND string( WHEN lt_texts IS NOT INITIAL
                           THEN |<p>Báo cáo gồm { lines( lt_texts ) } mục:</p><ul>{ lv_list }</ul>| ) &&
              |<p>Đây là email tự động từ hệ thống SAP, vui lòng không trả lời email này.</p></div>|.
  ENDMETHOD.


  METHOD get_admin_alert.
    CLEAR: es_mail, ev_error.

    set_recipients( EXPORTING iv_scenario = ms_config-admin_scenario
                    IMPORTING ev_error    = ev_error
                    CHANGING  cs_mail     = es_mail ).
    IF ev_error IS NOT INITIAL.
      RETURN.
    ENDIF.

    es_mail-subject = |{ ms_config-title } - Lỗi gửi báo cáo|.
    es_mail-body    = |<div style="font-family:Arial;font-size:10.5pt">| &&
                      |<p>Job gửi báo cáo { html( ms_config-title ) } không gửi được email:</p>| &&
                      |<p><b>{ html( iv_error ) }</b></p>| &&
                      |<p>Xem chi tiết trong nhật ký job (app Application Jobs), xử lý nguyên nhân | &&
                      |rồi chạy lại job thủ công.</p></div>|.
    ev_error = zcl_email_sender=>check( es_mail ).
  ENDMETHOD.


  METHOD send_report.
    TRY.
        IF get_sheets( ) IS INITIAL.
          add_log( iv_severity = if_bali_constants=>c_severity_information
                   iv_text     = |{ c_no_data }, không gửi email| ).
          RETURN.
        ENDIF.

        get_mail( IMPORTING es_mail  = DATA(ls_mail)
                            ev_error = rv_error ).
        IF rv_error IS INITIAL.
          DATA(ls_result) = zcl_email_sender=>send( ls_mail ).
          IF ls_result-ok = abap_false.
            rv_error = |Gửi email lỗi: { ls_result-message }|.
          ENDIF.
        ENDIF.
      CATCH cx_root INTO DATA(lx_error).
        " Ranh giới job: lỗi bất ngờ vẫn phải vào log và báo quản trị
        rv_error = lx_error->get_text( ).
    ENDTRY.

    IF rv_error IS NOT INITIAL.
      add_log( iv_severity = if_bali_constants=>c_severity_error
               iv_text     = rv_error ).
      RETURN.
    ENDIF.

    add_log( iv_severity = if_bali_constants=>c_severity_status
             iv_text     = |Đã gửi { ls_mail-subject } tới | &&
                           |{ lines( ls_mail-to_list ) + lines( ls_mail-cc_list ) + lines( ls_mail-bcc_list ) } | &&
                           |người nhận, trạng thái { ls_result-status }| ).
    LOOP AT ls_result-not_allowed INTO DATA(lv_address).
      add_log( iv_severity = if_bali_constants=>c_severity_warning
               iv_text     = |Bỏ người nhận { lv_address } (cấu hình email không cho phép)| ).
    ENDLOOP.
  ENDMETHOD.


  METHOD notify_admin.
    IF ms_config-admin_scenario IS INITIAL.
      RETURN.
    ENDIF.

    get_admin_alert( EXPORTING iv_error = iv_error
                     IMPORTING es_mail  = DATA(ls_mail)
                               ev_error = DATA(lv_error) ).
    IF lv_error IS INITIAL.
      DATA(ls_result) = zcl_email_sender=>send( ls_mail ).
      IF ls_result-ok = abap_false.
        lv_error = ls_result-message.
      ENDIF.
    ENDIF.
    IF lv_error IS NOT INITIAL.
      add_log( iv_severity = if_bali_constants=>c_severity_warning
               iv_text     = |Không gửi được email báo lỗi: { lv_error }| ).
    ENDIF.
  ENDMETHOD.


  METHOD open_log.
    IF ms_config-log_object IS INITIAL.
      RETURN.
    ENDIF.

    TRY.
        mo_log = cl_bali_log=>create_with_header(
                   header = cl_bali_header_setter=>create( object      = ms_config-log_object
                                                           subobject   = ms_config-log_subobject
                                                           external_id = |{ ms_config-file_prefix } { get_today( ) }| ) ).
      CATCH cx_bali_runtime.
        " Chưa tạo Application Log Object: job vẫn gửi email, chỉ không có log
        CLEAR mo_log.
    ENDTRY.
  ENDMETHOD.


  METHOD add_log.
    IF mo_log IS NOT BOUND.
      RETURN.
    ENDIF.

    DATA(lv_text) = CONV string( iv_text ).
    IF strlen( lv_text ) > c_max_log_text.
      lv_text = substring( val = lv_text len = c_max_log_text ).
    ENDIF.

    TRY.
        mo_log->add_item( cl_bali_free_text_setter=>create( severity = iv_severity
                                                            text     = CONV #( lv_text ) ) ).
      CATCH cx_bali_runtime.
        RETURN.
    ENDTRY.
  ENDMETHOD.


  METHOD save_log.
    IF mo_log IS NOT BOUND.
      RETURN.
    ENDIF.

    TRY.
        cl_bali_log_db=>get_instance( )->save_log( log                        = mo_log
                                                   assign_to_current_appl_job = abap_true ).
      CATCH cx_bali_runtime.
        RETURN.
    ENDTRY.
  ENDMETHOD.


  METHOD html.
    rv_html = escape( val = iv_text format = cl_abap_format=>e_html_text ).
  ENDMETHOD.
ENDCLASS.
