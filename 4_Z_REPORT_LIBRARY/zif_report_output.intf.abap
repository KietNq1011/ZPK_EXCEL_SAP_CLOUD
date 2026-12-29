"! Nguồn dữ liệu của một báo cáo xuất tệp - mỗi app viết MỘT lớp theo interface này.
"! Dựng tệp, gắn tệp lên dòng, gửi mail và chạy job do ZCL_REPORT_OUTPUT làm chung.
"! KietNT21/29.12.2026/Add
INTERFACE zif_report_output
  PUBLIC.

  TYPES:
    BEGIN OF ty_config,
      excel_id       TYPE zi_tb_ex_lib_i-excelid, " mã template trong app Excel Library
      file_prefix    TYPE string,              " tên tệp = file_prefix + _YYYYMMDD.xlsx
      title          TYPE string,              " tên báo cáo trong tiêu đề và thân thư
      mail_scenario  TYPE zde_email_scenario,  " người nhận báo cáo; trống = app không gửi mail
      admin_scenario TYPE zde_email_scenario,  " người nhận email báo lỗi của job; trống = không báo
      log_object     TYPE c LENGTH 20,         " Application Log Object của job; trống = không ghi log
      log_subobject  TYPE c LENGTH 20,
      attachment     TYPE zcl_attachment_line=>ty_config, " trống = app không gắn tệp lên dòng
    END OF ty_config.

  TYPES:
    BEGIN OF ty_sheet,
      line_id        TYPE zde_document_id, " dòng chứa sheet, từ zcl_attachment_line=>build_document_id
      line_text      TYPE string,          " tên dòng, liệt kê trong thân thư; trống = không liệt kê
      sheet_name     TYPE string,          " tên sheet mong muốn, được chuẩn hóa và tránh trùng
      template_sheet TYPE string,          " tên sheet mẫu trong template; trống = sheet đầu tiên
      data           TYPE REF TO data,     " cấu trúc dữ liệu của sheet, tên component = tag camelCase
    END OF ty_sheet,
    tt_sheets TYPE STANDARD TABLE OF ty_sheet WITH EMPTY KEY.

  "! Cấu hình cố định của báo cáo
  METHODS get_config
    RETURNING VALUE(rs_config) TYPE ty_config.

  "! Dữ liệu các sheet theo thứ tự trong tệp; rỗng = không có dữ liệu. Chỉ gọi một lần mỗi lượt xuất
  METHODS get_sheets
    RETURNING VALUE(rt_sheets) TYPE tt_sheets.

  "! Tùy chọn: sửa email mặc định (tiêu đề, thân thư, người nhận, tệp thêm) trước khi kiểm tra và gửi
  METHODS adjust_mail DEFAULT IGNORE
    CHANGING cs_mail TYPE zcl_email_sender=>ty_mail.

ENDINTERFACE.
